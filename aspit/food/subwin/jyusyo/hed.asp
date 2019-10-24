<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
</HEAD>

<%
	Dim agstrKenmei()
	Dim agintKenmeiCnt
	
	'メイン
	call asMain
	'call asJava
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
		
	'if not asGetData then exit sub
	
	
	'HTML文作成
	if Request.QueryString("hidYubinCD") = "" then%>
		<BODY bgcolor="papayawhip" onload="">
	<%else%>
		<BODY bgcolor="papayawhip" onload="document.frmSearch.submit();">
	<%end if%>
	<FORM action="body.asp" method="post" name="frmSearch" target="fraBody">
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="300px" height=20px  BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>  align="center">
		<TR bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<TD ALIGN="center" colspan="2"><FONT color=white>住所選択</FONT></td>
		</TR>
		<tr>
			<td NOWRAP WIDTH="90px" bgcolor=<% = SUBWIN_TABLE_TITLE %> >
				<font color="white">表示件数</font>
			</td>
			<td NOWRAP WIDTH=210px bgcolor="<% = SUBWIN_TABLE_FIELD %>" colspan="1" >
				<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value=5 >5</option>
					<option value=10 selected>10</option>
					<option value=15>15</option>
					<option value=20>20</option>
					<option value=25>25</option>
				</select>件
			</td>
		</tr>
		<!--<tr>
			<TD NOWRAP WIDTH=90px bgcolor=<% = SUBWIN_TABLE_TITLE %>>
				<FONT color=white>郵便番号検索</FONT>
			</TD>
			<TD NOWRAP WIDTH=110px bgcolor=<% = SUBWIN_TABLE_FIELD %>>
				<select name="selYubin" style="width: 100px;" onchange="if (document.frmSearch.selYubin.value!='NOSELECT'){document.frmSearch.txtYubin.value=document.frmSearch.selYubin.value;}">
					<option value="NOSELECT"></option> 
					<%call csMakeList(agstrKenmei,1,1,"NOSELECT",false,clng(agintKenmeiCnt))%>
				</select>
			</td>
			<TD NOWRAP WIDTH=100px bgcolor=<% = SUBWIN_TABLE_FIELD %>>
				<input type="button" name="btnSet" value="設定保存" onclick="" style="width:100px;">
			</td>
		</tr>-->
		<TR>
			<TD NOWRAP WIDTH=90px bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>郵便番号</FONT>
			</TD>
			<TD NOWRAP WIDTH=210px  bgcolor=<% = SUBWIN_TABLE_FIELD %> colspan="1">
			<INPUT type="text" name="txtYubin" maxlength=8 style="HEIGHT: 20px; WIDTH: 170px" value="<%=Request.QueryString("hidYubinCD")%>">＊
			</TD>
		</TR>
		<TR>
			<TD NOWRAP WIDTH=90px bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>住所</FONT>
			</TD>
			<TD NOWRAP WIDTH=210px  bgcolor=<% = SUBWIN_TABLE_FIELD %> colspan="1">
			＊<INPUT type="text" name="txtJyusyo" maxlength=30 style="HEIGHT: 20px; WIDTH: 170px">＊
			</TD>
		</TR>
	</table>
	<label id="divKensaku"></label>
	<input type="hidden" name="hidYubin" value="<%=Request.QueryString("hidYubin")%>">
	<input type="hidden" name="hidJyusyo" value="<%=Request.QueryString("hidJyusyo")%>">
	</FORM>
	</BODY>
	</HTML>
<%
end sub

sub asJava()
'************************************************************************
'*  関数名　　: Sub asJava()
'*  版数　　　: 001
'*  機能概要　: INNERHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintIdx
%><!--
<script language="javascript">

	//xFlg = 0 郵便番号検索
	//xFlg = 1 住所部分検索
	var asHTML
	function asChange(xFlg){
	if (xFlg==1){
		asHTML = "<table WIDTH=240px BORDER=1 CELLSPACING=1 CELLPADDING=2 " 
		asHTML = asHTML + "bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> "
		asHTML = asHTML + "bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> "
		asHTML = asHTML + "bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %> align='center'> "
		asHTML = asHTML + "	<TR><TD NOWRAP WIDTH=65px bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>住所</FONT></TD>"
		asHTML = asHTML + "		<TD NOWRAP WIDTH=235px  bgcolor=<% = SUBWIN_TABLE_FIELD %> >＊<INPUT type='text' name='txtJyusyo' maxlength=50 style='HEIGHT: 20px; WIDTH: 190px'>＊</TD></TR></table>"
		divKensaku.innerHTML = asHTML
	}
	else{
		if (xFlg==0){
		asHTML = "<table WIDTH=240px BORDER=1 CELLSPACING=1 CELLPADDING=2 " 
		asHTML = asHTML + "bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> "
		asHTML = asHTML + "bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> "
		asHTML = asHTML + "bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %> align='center'> "
		asHTML = asHTML + "	<TR><TD NOWRAP WIDTH=65px bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>郵便番号</FONT></TD>"
		asHTML = asHTML + "		<TD NOWRAP WIDTH=235px bgcolor=<% = SUBWIN_TABLE_FIELD %> ><INPUT type='text' name='txtYubin' maxlength=7 style='HEIGHT: 20px; WIDTH: 135px'>＊</TD></TR></table>"
		divKensaku.innerHTML = asHTML
		}
		else
		{
		asHTML = "<table WIDTH=240px BORDER=1 CELLSPACING=1 CELLPADDING=2 " 
		asHTML = asHTML + "bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> "
		asHTML = asHTML + "bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> "
		asHTML = asHTML + "bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %> align='center'> "
		asHTML = asHTML + "	<TR><TD NOWRAP WIDTH=65px bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>市外局番</FONT></TD>"
		asHTML = asHTML + "		<TD NOWRAP WIDTH=235px bgcolor=<% = SUBWIN_TABLE_FIELD %> ><INPUT type='text' name='txtShigai' maxlength=6 style='HEIGHT: 20px; WIDTH: 135px'>＊</TD></TR></table>"
		divKensaku.innerHTML = asHTML
		}
	}
	}

</script>
--><%
end sub

function asGetData() 
'************************************************************************
'*  関数名　　: Sub asGetData() as Boolean
'*  版数　　　: 001
'*  機能概要　: マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
	
	asGetData = false	'初期化
	
	apstrSQL = "SELECT REPLACE(新郵便番号,'-',''),新郵便番号 FROM M_住所 where 新郵便番号 like '60%' group by 新郵便番号 order by 新郵便番号"
	select case cfMkArraySearchData(apstrSQL,agintKenmeiCnt,agstrKenmei,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select

	asGetData = true	'戻値ｾｯﾄ
			
end function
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
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "住所マスタが登録されていません"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorMsg=<% = apstrMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
end sub
%>