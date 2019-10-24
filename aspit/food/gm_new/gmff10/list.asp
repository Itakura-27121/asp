<%@ Language=VBScript %>
<% Option Explicit%>
<%
'************************************************************************
'*  ファイル名      : list.asp
'*  版数            : 001
'*  機能概要        : 検索画面を作成
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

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
function afDataChk()
{	
	//全角から半角へ変更(txtFrom)
	<% csToHankaku "document.frmChgPage.txtFrom" %>
	//数値チェック(txtFrom)
	<% csIsNumeric "document.frmChgPage.txtFrom" %>
	//全角から半角へ変更(txtTo)
	<% csToHankaku "document.frmChgPage.txtTo" %>
	//数値チェック(txtTo)
	<% csIsNumeric "document.frmChgPage.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmChgPage.txtFrom","document.frmChgPage.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmChgPage.txtName" %>
	//時刻チェック
	if(((document.frmChgPage.selHour.value=="") && (document.frmChgPage.selMin.value!="")) ||
		((document.frmChgPage.selHour.value!="") && (document.frmChgPage.selMin.value==""))){
		alert("時刻の設定が正しくありません");
		if(document.frmChgPage.selHour.value==""){
			document.frmChgPage.selHour.focus();
		}else{
			document.frmChgPage.selMin.focus();
		}
		return false;
	}
	return true;
}

//指定時刻のセット
function asSetZikoku(xHour,xMin)
{
	if(document.frmChgPage.selHour.value==""){
		frmChgPage.hidZikoku.value = "";
	}else{
		frmChgPage.hidZikoku.value = xHour + ":" + xMin;
	}
}

//選択時にパターンCDをコマンド画面のフォーム(hidPatternCd)に送る
function asDataSend(xPatternCd)
{
	//明細表示用
	frmMeisai.hidPatternCd.value = xPatternCd;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}


//-->
</script>

<%
	Call csSetCookie
	
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim agintHyoujiKensu		'表示件数
	Dim aglngKigyoCd			'企業CD
	
	'メイン
	Call asMain
	
	'DB接続解除
	Call cfCloseDatabase

	Call csSetCookie
	
Sub asMain()
Dim xIdx

	'セッションチェック
	if not cfSessionChk then exit sub
	aglngKigyoCd = Session("wk_ComCD")
	
	'表示件数
	agintHyoujiKensu = cint(Request("selHyoujiKensuList"))
	
	'DB接続
	if Not(cfConnectDatabase) then
		Call asDisplayMsg(99)
		exit sub
	end if
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
	
		'HTML文作成 %>
		<center>
		<body onload="document.frmChgPage.selHyoujiKensuList.focus();">
		<form action="list.asp" method="post" name="frmChgPage" target="fraList" onsubmit="return false">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
		<p>
		<table WIDTH="255px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">パターン検索</font></td>
		</tr>
		</table>
		<table WIDTH="255px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr WIDTH="240px">
				<td NOWRAP WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">表示件数</font>
				</td>
				<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<select size="1" id="HyoujiList" name="selHyoujiKensuList" style="WIDTH:45px">
	<%	
				for xIdx=5 to 25 step 5
					if xIdx=cint(agintHyoujiKensu) then
	%>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
	<%
					else
	%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
	<%
					end if
				next
	%>
					</select>
					<font color="black">件</font></td>
			</tr>
			<tr>
				<td NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %>>
					<font color=white>コード</font></td>
				<td NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %> >
					<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength="2" style="text-align:right">
					～
					<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength="2" style="text-align:right"></td></tr>
			<tr>
				<td NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %>>
					<font color=white>名称</font></td>
				<td NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %> >
				＊<input type="text" name="txtName" style="HEIGHT: 22px; WIDTH: 135px" maxlength="30">＊</td></tr>
			<tr>
				<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">時刻</font></td>
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<SELECT name="selHour" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(0,"",true)%>
				</SELECT>&nbsp;：
				<SELECT name="selMin" style="HEIGHT: 22px;WIDTH: 40px;">
				<%call asDropbox_time(1,"",true)%>
				</SELECT>
				<input type="hidden" name="hidZikoku">
				</td></tr>  
		</table>
		<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
		 onclick=" if (afDataChk()){asSetZikoku(frmChgPage.selHour.value,frmChgPage.selMin.value);asSetCookie(frmChgPage.selHyoujiKensuList.value);frmChgPage.submit();}" id="button1" name="btnSerch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
		</form>
		</body>
		</center>
</html>

		<%
		exit sub
	end if
		
	'SQL文
	xStr = "SELECT ﾊﾟﾀｰﾝCD,ﾊﾟﾀｰﾝ名称,開始時刻,終了時刻 FROM M_ｼﾌﾄﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
	if Request("txtFrom")<>"" then
		xStr = xStr & " AND ﾊﾟﾀｰﾝCD >= " & Request("txtFrom")
	end if
	if Request("txtTo")<>"" then
		xStr = xStr & " AND ﾊﾟﾀｰﾝCD <= " & Request("txtTo")
	end if
	if Request("txtName")<>"" then
		xStr = xStr & " AND ﾊﾟﾀｰﾝ名称 LIKE " & "'%" & Request("txtName") & "%'"
	end if
	if Request("hidZikoku")<>"" then
		xStr = xStr & " AND"
		xStr = xStr & " (CASE WHEN 開始時刻 < 終了時刻 THEN"
		xStr = xStr & "  (CASE WHEN 開始時刻 <= '" &  Request("hidZikoku") & "' AND 終了時刻 >= '" &  Request("hidZikoku") & "' THEN 'OK' ELSE 'NG' END)"
		xStr = xStr & "   ELSE (CASE WHEN 開始時刻 > '" &  Request("hidZikoku") & "' AND 終了時刻 < '" &  Request("hidZikoku") & "' THEN 'NG' ELSE 'OK' END)"
		xStr = xStr & "  END) = 'OK'"
	end if
	xStr = xStr & " ORDER BY ﾊﾟﾀｰﾝCD"
		
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,false)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		Call  asDisplayMsg(10)
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		Call  asDisplayMsg(20)
	case SQL_NG
	'DBエラー時の処理
		Call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gmff10")
		Call  asDisplayMsg(99)
	case else
	'HTML文作成
		Call asEditHTML
	end select
end sub
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　      : asEditHTML
'*  版数　　　      : 001
'*  機能概要　      : 検索データ表示HTML文作成
'*  引数　　　      : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<BODY>
	<% 
	'ページ判定処理
	select case agintResultFlg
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
	
	if agintResultFlg <> BUTTON_NONE then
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
		<input type="hidden" name="txtName" value=<% = Request("txtName") %>>
	</FORM>
</BODY>
</HTML>
<%
end sub
%>
<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　      : asKekkaTbl
'*  版数　　　      : 001
'*  機能概要　      : 検索結果のテーブルHTML文作成
'*  引数　　　      : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
Dim xIdx 

	%>
	<table WIDTH="275px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr><td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngTotalData %></strong></font>
		<font color="white">件（</font>
		<select name="selPage" style="WIDTH: 45px" onchange="MovePage(this.value);">
		<%for xIdx=1 to (clng(aglngTotalData)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu)
			if xIdx = clng(aglngRcdNum)/clng(agintHyoujiKensu)+1 then
				%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
			else
				%><option value="<%=xIdx%>"><%=xIdx%></option><%
			end if
		next%></select>
		<font color="white"> / <% = (clng(aglngTotalData)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu) %>ページ）
		</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="275px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<form action method="post" name="frmList">
	<tr>
		<td width="40px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="145px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">パターン名称</font></td>
		<td width="90px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">パターン時刻</font></td></tr>
	<%
	xIdx = 0
	Do until xIdx > ubound(agstrTblData,2) %>
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--パターンCD-->
			<td align="right">
			<a href="javascript:asDataSend(<% = agstrTblData(0,xIdx)%>);frmMeisai.submit();"><% = agstrTblData(0,xIdx) %></a></td>
			<!--パターン名称-->
			<td>
			<a nowrap href="javascript:asDataSend(<% = agstrTblData(0,xIdx)%>);frmMeisai.submit();"><% = agstrTblData(1,xIdx) %></a></td>
			<!--パターン時刻-->
			<td align="right"><% = agstrTblData(2,xIdx) %>～<% = agstrTblData(3,xIdx) %></td>
		</tr>
		<%
		 xIdx = xIdx + 1
	Loop
	%>
	</table>
	</form>
<!--明細表示-->
<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="hidPatternCd"> 
</form>

<script Language="JavaScript">
<!--
function MovePage(xNum)
{
	frmChgPage.hidKensakuHoukou.value=1;
	frmChgPage.hidRcdNumber.value=<% = agintHyoujiKensu%> * (xNum - 2);
	frmChgPage.submit();
}
//-->
</script>
	<%
end sub
%>
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　      : asDisplayMsg
'*  版数　　　      : 001
'*  機能概要　      : ﾒｯｾｰｼﾞ文作成
'*  引数　　　      : 無し
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
Dim apstrMsg
	select case apintMsgCd
	case 10
		apstrMsg = "検索データはありませんでした"
	case 20
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	end select
	
	'HTML作成
	if apintMsgCd < 10 then
%>
		<script language="JavaScript">
		<!--
		function Display_HTML()
		{
			parent.location.href="data_none.asp?xMsg=<%=apstrMsg%>";
		}
		-->
		</script>
		<body onload="Display_HTML();">
		</body>
		</html>
<%	
	else
%>
		<body>
			<center>
			<strong><font color="red"><%=apstrMsg%></font></strong>
			<p>
			<form action="list.asp" method="post" name="frmChgPage" target="fraList">
				<input type="submit" value="検索画面に戻る" id="button1" name="subReturn">
				<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></center>
		</body>
		</html>
<%
	end if
	
end sub
%>
