<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 店舗メニューマスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/09/13 Ver 001 版数を001とする  by 山村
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
function ChkFromTo()
{	
	//全角から半角へ変更(txtFrom)
	<% csToHankaku "document.frmKensaku.txtFrom" %>
	if (csFuncChkZenkaku(document.frmKensaku.txtFrom)==false){return false};//全角チェック
	//全角から半角へ変更(txtTo)
	<% csToHankaku "document.frmKensaku.txtTo" %>
	if (csFuncChkZenkaku(document.frmKensaku.txtTo)==false){return false};//全角チェック
	//大小比較チェック
	<% csNumcompare "document.frmKensaku.txtFrom","document.frmKensaku.txtTo" %>
	return true;
}

function asDataSend(apintTenpoCd)
{
	//明細表示用
	frmMeisai.txtShokuzaiCd.value = apintTenpoCd;
}

//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	parent.fraCommand.document.frmKensaku.submit();
	csSetCookie("DefaultKensu",apintKensu);
}



<%csFuncChkSQL%>
<% call csFuncChkZenkaku %>

-->
</script>

<%

	Dim aglngFrom				'検索範囲From
	Dim aglngTo					'検索範囲To
	Dim agstrKensakuNm			'検索条件名称
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim agblnResultFlg			'検索結果フラグ
	Dim agintIndex	
	Dim agstrWhere				'WHERE条件
	
	Dim aglngKigyoCd			'企業CD
	
	Dim apArrayDaibunruiMData()	'大分類用配列
	Dim apArrayChubunruiMData()	'中分類用配列
	Dim apDaibunruiDataCnt	'大分類用配列数
	Dim apChubunruiDataCnt	'中分類用配列数
	Dim apDaiBunruiCd			'大分類CD
	Dim apChuBunruiCd			'中分類CD

	'定数宣言
	Dim HYOUJI_KENSU 			'表示件数			 	
	
	'メイン
	call asMain

	call csSetCookie
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	aglngKigyoCd = Session("wk_ComCD")
			
	'表示件数
	HYOUJI_KENSU = cInt(Request("selHyoujiKensuList"))
		
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		
		'SQL文
		xStr = " SELECT 店舗CD,店舗名称 FROM M_店舗" & _
			   " WHERE 企業CD = " & aglngKigyoCd & _
			   " AND 店舗区分 = 0 " & _
			   " ORDER BY 店舗CD"
		
		'検索データの取得
		agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTblData,True)
		select case agintResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			call asDisplayMsg(1)
			exit sub
		case SQL_NG
		'DBエラー時処理
			call asDisplayMsg(99)
			exit sub
		case else
		'HTML文作成
			call asKensaku_HTML
		end select
		exit sub
	end if
		
		
	select case Request("DownLoadFlg")
	case "1"
	'ﾀﾞｳﾝﾛｰﾄﾞ
		call asSetWhere(1)
		if not(afGetField()) then exit sub
		exit sub
	case else
		'検索結果表示
		call asSetWhere(0)
			'SQL文
			xStr = " SELECT M_基本食材.大分類CD,M_大分類.大分類名称, M_基本食材.基本食材CD, M_基本食材.食材略称" & _
				   " FROM M_基本食材 LEFT JOIN M_大分類" & _
				   " ON (M_基本食材.大分類CD = M_大分類.大分類CD)" & _
				   " AND (M_基本食材.企業CD = M_大分類.企業CD)" & _
				   " WHERE " & agstrWhere & _
			       " ORDER BY M_基本食材.大分類CD, M_基本食材.基本食材CD" 
	
			'検索開始レコード位置設定
			aglngRcdNum = Request("hidRcdNumber")

			'検索データの取得
			agintResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(HYOUJI_KENSU),aglngRcdNum,aglngTotalData,agstrTblData,True)
	
			select case agintResultFlg
			case SQL_DATA_NONE
			'データ無し処理
				call  asDisplayMsg(10)
			case SQL_DATA_DEL
			'他ユーザからのデータ削除時の処理
				call  asDisplayMsg(20)
			case SQL_NG
			'DBエラー時の処理
				call  asDisplayMsg(99)
			case else
				call asEditHTML			
			end select
		end select
end sub
%>

<%
Sub asKensaku_HTML()
'************************************************************************
'*  関数名　　: asKensaku_HTML
'*  版数　　　: 001
'*  機能概要　: 検索条件入力HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/13 Ver 001 版数を001とする  by t.tanaka
'************************************************************************
Dim xIndx 

if (asCreateComboSQL=false) then exit sub	
%>	
<center>
<body onload="document.frmKensaku.txtFrom.focus();csChgSecondListValue(frmKensaku.selChuBunrui,frmKensaku.selDaiBunrui.selectedIndex,'NOSELECT',true,true,ChuBunruiCd,ChuBunruiNm,ChuBunruiCnt);CommandRedrawNone();">
	<form action="list.asp" method="post" name="frmKensaku" target="fraList" onsubmit="return false">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<input type="hidden" name="DownLoadFlg">
	<p>
	<table WIDTH="250px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">メニュー検索</font></td></tr>
	</table>
	<table WIDTH="250px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">表示件数</font></td>
		<td NOWRAP WIDTH="" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="HyoujiList" name="selHyoujiKensuList" style="WIDTH:45px">
		<%	
		for xIndx=5 to 25 step 5
			if xIndx=Cint(HYOUJI_KENSU) then
			%>
				<option value="<%=xIndx%>" selected><%=xIndx%></option>
			<%
			else
			%>
				<option value="<%=xIndx%>"><%=xIndx%></option>
			<%
			end if
		next
		%>
			</select>
			<font color="black">件</font></td></tr>
	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">コード</font></td>
		<td NOWRAP WIDTH="100%" bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
		<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 76px" maxlength="13" style="text-align:right">
		～
		<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 76px" maxlength="13" style="text-align:right"></td></tr>			
	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">名称</font></td>
		<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊</td></tr>
	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">大分類</font></td>
		<td NOWRAP WIDTH="" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="idDaiBunrui" name="selDaiBunrui" style="WIDTH:100%" onchange="csChgSecondListValue(frmKensaku.selChuBunrui,frmKensaku.selDaiBunrui.selectedIndex,null,true,true,ChuBunruiCd,ChuBunruiNm,ChuBunruiCnt);">
			<%	call csMakeList(apArrayDaibunruiMData,0,1,null,true,apDaibunruiDataCnt)%>
			</select>
			</td></tr>
	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">中分類</font></td>
		<td NOWRAP WIDTH="" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="idChuBunrui" name="selChuBunrui" style="WIDTH:100%">
			</select>
			</td></tr>
	</table>
	<p>
	<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px"
	 onclick=" if (ChkFromTo()){csFuncChkSQL(frmKensaku.txtKana);asSetCookie(frmKensaku.selHyoujiKensuList.value);frmKensaku.submit();}" id="button1" name="btnSerch">
	<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear"></form>
	</center>		
	</body>
	</html>

<%
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: frmKekka結果表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/13 Ver 001 版数を001とする  by t.tanaka
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<BODY onload = "CommandRedrawOK();">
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
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=1 CELLPADDING=1>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
					onclick="frmKekka.hidKensakuHoukou.value=2;frmKekka.DownLoadFlg.value=0;frmKekka.submit();"></TD>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
					onclick="frmKekka.hidKensakuHoukou.value=1;frmKekka.DownLoadFlg.value=0;frmKekka.submit();"></TD></TR>
		</TABLE>
	<%
	end if
	
	'結果表示	
	call asKekkaTbl
	%>
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="txtShokuzaiCd"></form>	
	</BODY>
</HTML>
<%
end sub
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xstrTblData
Dim xIntIndx 
Dim xIntDaiBunruiCd
Dim i
%>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<FORM action="list.asp" method="post" name="frmKekka" target="fraList">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngTotalData %></strong></font>
		<font color="white">
		件（</font>
		<%if ccur(aglngTotalData) <= ccur(HYOUJI_KENSU) then%>
			<font color=white>1</font>
		<%else%>
		<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(this.value);frmKekka.DownLoadFlg.value=0;frmKekka.submit();">
		<%for i=1 to ccur((aglngTotalData+HYOUJI_KENSU-1)\HYOUJI_KENSU)
			if i = clng(aglngRcdNum)/clng(HYOUJI_KENSU)+1 then
				%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
			else
				%><OPTION value="<%=i%>"><%=i%></OPTION><%
			end if
		next%></SELECT>
		<%end if%>
		<font color=white>/ <% = (aglngTotalData+HYOUJI_KENSU-1)\HYOUJI_KENSU %>ページ）</FONT>		
		</td></tr>
	</table>
	
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="27%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="73%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">メニュー名称</font></td></tr>

	<%

	xIntIndx = 0
	xIntDaiBunruiCd=99999
	Do until xIntIndx > ubound(agstrTblData,2)
	
		If Clng(agstrTblData(0,xIntIndx)) = 0 Then
			xstrTblData = 99999
		Else
			xstrTblData = clng(agstrTblData(0,xIntIndx))
		End If
		if clng(xIntDaiBunruiCd)<>xstrTblData then
			xIntDaiBunruiCd=clng(agstrTblData(0,xIntIndx))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td colspan=2><%=agstrTblData(1,xIntIndx)%></td></tr>
		<% else %>	
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--メニューCD-->
			<td align="right">
			<a href="javascript:asDataSend('<% = agstrTblData(2,xIntIndx)%>');frmMeisai.submit();"><% = agstrTblData(2,xIntIndx) %></a></td>
			<!--メニュー名称-->
			<td>
			<a href="javascript:asDataSend('<% = agstrTblData(2,xIntIndx)%>');frmMeisai.submit();"><% = agstrTblData(3,xIntIndx) %></a></td>
		</tr>
		<%
		 xIntIndx = xIntIndx + 1
		end if
	Loop
	%>

		<input type="hidden" name="hidKensakuHoukou"value=<% = Request("selPage") %>>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = HYOUJI_KENSU %>>
		<input type="hidden" name="hidtxtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="hidtxtTo" value=<% = aglngTo %>>
		<input type="hidden" name="hidtxtKana" value="<% = agstrKensakuNm %>">
		<input type="hidden" name="hidDaiBunrui" value="<% = apDaiBunruiCd %>">
		<input type="hidden" name="hidChuBunrui" value="<% = apChuBunruiCd %>">
		<input type="hidden" name="DownLoadFlg">
		
		

		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		<input type="hidden" name="selDaiBunrui" value="<% = apDaiBunruiCd %>">
		<input type="hidden" name="selChuBunrui" value="<% = apChuBunruiCd %>"></FORM>
	</table>
	<%
end sub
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
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg
Dim apintPhase

	apintPhase = 0
	select case apintMsgCd
	case 1
		apstrMsg = "基本食材マスタに該当データがありません"
	case 10
		apstrMsg = "検索データはありませんでした"
		apintPhase = 1
	case 20
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
<body onload = "CommandRedrawNone();">
	<center>
	<strong><font color="red"><%=apstrMsg%></font></strong>
	<p>
	<form action="list.asp" method="post" name="frmKekka" target="fraList">
		<input type="submit" value="検索画面に戻る" id="button1" name="subReturn">
		<input type="hidden" name="selHyoujiKensuList" value=<% = HYOUJI_KENSU %>></FORM></center>
</body>
</html>
<%	
end sub


function asCreateComboSQL()
'************************************************************************
'*  関数名      : asCreateComboSQL
'*  版数        : 001
'*  機能概要    : コンボ作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/01/19 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	asCreateComboSQL= false
	'M_大分類検索
	
	'SQL文
	xStr = " SELECT 大分類CD,大分類名称 FROM M_大分類" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " ORDER BY 大分類CD"	
		   
	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,apDaibunruiDataCnt,apArrayDaibunruiMData,True)
	
	select case agintResultFlg
	'case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'	 call asDisplayMsg(8)
	'	 exit function
	case SQL_NG
	'Dbエラー時処理
		 call asDisplayMsg(99)
		 exit function
	case else	
	'M_中分類検索
	'SQL文
	xStr = " SELECT 大分類CD,中分類CD,中分類名称 FROM M_中分類" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " ORDER BY 大分類CD,中分類CD"
		   
	'検索データの取得
		agintResultFlg = cfMkArraySearchData(xStr,apChubunruiDataCnt,apArrayChubunruiMData,True)
		select case agintResultFlg
		'case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		'	call asDisplayMsg(9)
		'	exit function
		case SQL_NG
		'Dbエラー時処理
			call asDisplayMsg(99)
			exit function
		end select

	' Java配列作成（大分類）
	' メニューグループ用Java配列作成		
		cgstrSecondValueNm	= "ChuBunruiCd"									'中分類VALUE JAVA格納配列名
		cgstrSecondTextNm = "ChuBunruiNm"									'中分類TEXT JAVA格納配列名
		cgstrSecondCountNm	= "ChuBunruiCnt"								'中分類毎カウント JAVA格納配列名

		call csMoveArray(apArrayDaibunruiMData,cgintFirst)					'大分類セット
		call csMoveArray(apArrayChubunruiMData,cgintSecond)					'中分類セット
		call csMakeSecondArray(agintResultFlg,apDaibunruiDataCnt,0,0,1,2)	'Java配列セット
		call csChgSecondListValue		
	end select
	asCreateComboSQL=true
End function
%>
<%
sub asSetWhere(xPhase)
'************************************************************************
'*  関数名　　: asSetWhere(apPhase) 
'*  版数　　　: 001
'*  機能概要　: 検索条件の作成
'*  引数　　　: apPhase:ﾌｪｰｽﾞ 0:検索時 1:ダウンロード時 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/10 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2002/03/08 Ver 002 仕入先起動＆店舗選択時の食材の絞込み追加  by 宮城
'************************************************************************
Dim apintidx
Dim apFlg

on error resume next

	Select Case xPhase
		Case 0
		
			'基本食材CD
			aglngFrom = Request("txtFrom")
			if aglngFrom="" then
				aglngFrom = 0
			end if
			aglngTo = Request("txtTo")
			if aglngTo="" then
				aglngTo = "ZZZZZZZZZZZZZ"
			end if
	
			agstrKensakuNm = Request("txtKana")
			apDaiBunruiCd = Request("selDaiBunrui")
			apChuBunruiCd = Request("selChuBunrui")		
		
		Case 1
			'基本食材CD
			aglngFrom = Request("hidtxtFrom")
			if aglngFrom="" then
				aglngFrom = 0
			end if
			aglngTo = Request("hidtxtTo")
			if aglngTo="" then
				aglngTo = "ZZZZZZZZZZZZZ"
			end if
	
			agstrKensakuNm = Request("hidtxtKana")
			apDaiBunruiCd = Request("hidDaiBunrui")
			apChuBunruiCd = Request("hidChuBunrui")		
		
	End Select

	'WHERE文作成
	agstrWhere = "M_基本食材.企業CD = " & aglngKigyoCd & " "
	
	'Where条件分作成
	'コード
	agstrWhere = agstrWhere & " AND M_基本食材.基本食材CD >='" & aglngFrom & "' AND M_基本食材.基本食材CD <= '" & aglngTo & "'"
	'名称
	if agstrKensakuNm <> "" then
		agstrWhere = agstrWhere & " AND M_基本食材.食材略称 LIKE '%" & agstrKensakuNm & "%'" 
	end if
	'大分類
	If Not(apDaiBunruiCd = "NOSELECT" OR apDaiBunruiCd = "") Then
		agstrWhere = agstrWhere & " AND M_基本食材.大分類CD = " & apDaiBunruiCd
	End If
	'中分類
	If Not(apChuBunruiCd = "NOSELECT" OR apChuBunruiCd = "") Then
		agstrWhere = agstrWhere & " AND M_基本食材.中分類CD = " & apChuBunruiCd
	End If

end sub
%>
<%
function afGetField()
'************************************************************************
'*  関数名　　: afGetField 
'*  版数　　　: 001
'*  機能概要　: Fieldデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/10 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrResultFlg
Dim aplngCnt
Dim apstrField()
Dim apstrDowloadKey
Dim apIdx
Dim apstrView 
Dim apTempCd
Dim apResult

	apstrView = "M_基本食材"
	
	afGetField = false		'戻り値初期化
		
	'ﾌｨｰﾙﾄﾞ名取得
	xStr = "SELECT dbo.syscolumns.name,dbo.syscolumns.colorder " & _
		   "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " & _
		   "dbo.sysobjects.id=dbo.syscolumns.id " & _
		   "WHERE dbo.sysobjects.name= '" & apstrView & "'" & _
		   "ORDER BY dbo.syscolumns.colorder"

	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,aplngCnt,apstrField,true)
	
	select case agintResultFlg
	case SQL_NG
		call asDisplayMsg(99)
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(2)
	case else
		apstrDowloadKey=""
		for apIdx=0 to ubound(apstrField,2)
			select case apstrField(0,apIdx)
			'ダウンロードしない項目
			case "ﾕｰｻﾞID", "更新日付"
			'ダウンロード項目の設定
			case else
				if cint(apIdx)=0 then
					apstrDowloadKey = apstrField(1,apIdx)
				else
					apstrDowloadKey = apstrDowloadKey & "," & apstrField(1,apIdx)
				end if
			end select
		next
		
		'ﾀﾞｳﾝﾛｰﾄﾞ
		agstrWhere = " AND " & agstrWhere 
	
		apResult = afDownLoadSQL(apstrView,apstrDowloadKey,"企業CD",agstrWhere,"kihonsyokuzai",false,aglngKigyoCd)

		select case apResult
		case SQL_NG	'ﾃﾞｰﾀ取得失敗
			call asDisplayMsg(99)
			exit function
		case SQL_DATA_DEL,SQL_DATA_NONE	'ﾃﾞｰﾀ無し
			call asDisplayMsg(1)
			exit function
		end select		
		afGetField = true		'戻り値ｾｯﾄ	
	end select

end function
%>
<%
function afDownLoadSQL(apstrTblNm,apsteSelLine,apstrKeyNm,apstrWhere,apstrDownNm,apFlg,apKyeyCd)
'************************************************************************
'*  関数名　　	: afDownLoadSQL
'*  版数　　　	: 001
'*  機能概要　	: ﾃﾞｰﾀﾀﾞｳﾝﾛｰﾄﾞ用SQL文作成(csv)
'*  引数　　　	: apstrTblNm:ﾃｰﾌﾞﾙ名称,apsteSelLine:選択項目(カンマ編集)
'*				: apstrKeyNm:Keyﾁｪｯｸ(企業CD) apstrWhere:where条件
'*				: apstrDownNm:ﾀﾞｳﾝﾛｰﾄﾞFile名
'*				: apFlg: true:最終行ﾌﾗｸﾞﾀﾞｳﾝﾛｰﾄﾞ false:最終行ﾌﾗｸﾞ無(項目名のみ)
'*  戻り値　　	: SQL_DATA_NONE,SQL_DATA_DEL, ﾃﾞｰﾀ無し,SQL_NG 異常終了,SQL_SUCCESS 成功
'*      　　　	: 
'*  備考　　　	: cfDownLoadSQLのダウンロードファイル名称指定版
'*  更新履歴　	: 2001/11/30 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrResultFlg
Dim aglngCnt
Dim agstrField()
Dim	apintIdx		'ｶｳﾝﾀ
Dim aglngDataCnt
Dim agstrTblData()
Dim apstrGroup
Dim apselKeyNm

	'ﾌｨｰﾙﾄﾞ名取得
	xStr = "SELECT dbo.syscolumns.name,CASE WHEN dbo.syscolumns.xtype=167 THEN 0 ELSE 1 END " & _
		   "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " & _
		   "dbo.sysobjects.id=dbo.syscolumns.id " & _
		   "WHERE dbo.sysobjects.name= '" & apstrTblNm & "' " & _
		   "AND dbo.syscolumns.colorder IN (" & apsteSelLine & ") " & _
		   "ORDER BY dbo.syscolumns.colorder"

	'検索データの取得
	apstrResultFlg = cfMkArraySearchData(xStr,aglngCnt,agstrField,true)
	
	if apstrResultFlg <> SQL_SUCCESS then
		cfDownLoadSQL2 = apstrResultFlg		'2を追加 miyagi
		exit function
	end if

	'SQL文作成
	xStr = "SELECT "
	apstrGroup = "GROUP BY "
	apintIdx = 0
	Do until apintIdx > aglngCnt - 1
		if xStr <> "SELECT " then
			xStr = xStr & ","
			apstrGroup= apstrGroup & ","
		end if
		
		xStr = xStr & agstrField(0,apintIdx)
		apstrGroup = apstrGroup & agstrField(0,apintIdx)
		apintIdx = apintIdx + 1
	loop
	
	
	if isnull(apstrKeyNm) then
		xStr = xStr & " FROM " & apstrTblNm
	else
		xStr = xStr & " FROM " & apstrTblNm & " WHERE " & apstrKeyNm & " = " & clng(apKyeyCd)
	end if
	
	if not(isnull(apstrWhere)) then
		xStr = xStr & " " & apstrWhere & " " & apstrGroup
	else
		xStr = xStr & " " & apstrGroup
	end if

	'検索データの取得
	apstrResultFlg = cfMkArraySearchData(xStr,aglngDataCnt,agstrTblData,true)

	if apstrResultFlg <> SQL_SUCCESS then
		cfDownLoadSQL2 = apstrResultFlg		
		exit function
	end if

	'ダウンロード
	call csDownLoad(agstrField,agstrTblData,apstrDownNm,false,apFlg)
			
end function
%>


<script Language="JavaScript">
<!--
function MovePage(xNum)
{
	ajDisable();

	frmKekka.hidKensakuHoukou.value=1;
	frmKekka.hidRcdNumber.value=<% = HYOUJI_KENSU%> * (xNum - 2);
	frmKekka.submit();
}

function ajDisable(){
<%
	select case agblnResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
%>
	frmKekka.btnBack.disabled=true;
<%
	case BUTTON_BOTH
	'途中のページのときの処理
%>
	frmKekka.btnBack.disabled=true;
	frmKekka.btnNext.disabled=true;
<%
	case BUTTON_NEXT
	'最初のページのときの処理
%>
	frmKekka.btnNext.disabled=true;
<%
	end select
%>
	frmKekka.selPage.disabled=true;
}

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.document.imgDownLoad.src="../images/download.gif";
	parent.fraCommand.document.imgDownLoad.disabled=false;
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.document.imgDownLoad.src="../images/download_disable.gif";
	parent.fraCommand.document.imgDownLoad.disabled=true;
}
	-->
</script>