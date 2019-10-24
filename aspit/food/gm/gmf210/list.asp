<%@ Language=VBScript %><% Option Explicit %>
<%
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
'*  機能概要　　　: 業者企業食材マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　	 : 2001/03/16 Ver 001 版数を001とする  by 白石
'*				 : 2001/05/14 Ver 003 ﾃｰﾌﾞﾙﾚｲｱｳﾄ変更対応　by 山村
'*               : 2005/07/26 Rev5.7.25 配送パターン追加対応 by 安倍
'*               : Rev 11.12.20 検索条件に取扱食材追加 by 田坂
'************************************************************************
%>

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
<%
	call csFuncChkSyokuzaiCd
%>
//検索内容のチェック
function afChkSearch()
{	
	if (csFuncChkSyokuzaiCd(frmSearch.txtFrom,'コード',true)==false){return false};
	if (csFuncChkSyokuzaiCd(frmSearch.txtTo,'コード',true)==false){return false};

	//全角から半角へ変更(txtFrom)
	<% 'csToHankaku "document.frmSearch.txtFrom" %>
	//数値チェック(txtFrom)
	<% 'csIsNumeric "document.frmSearch.txtFrom" %>
	//全角から半角へ変更(txtTo)
	<% 'csToHankaku "document.frmSearch.txtTo" %>
	//数値チェック(txtTo)
	<% 'csIsNumeric "document.frmSearch.txtTo" %>
	//大小比較チェック
	<% 'csNumcompare "document.frmSearch.txtFrom","document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtKana" %>
	return true;
}

//明細表示用
function afDataSend(xCd,yCd,zCd,xID)
{
	if (yCd=="" || yCd==null){
		frmMeisai.submitFlg.value=0;}
	
	//明細表示用
	frmMeisai.hidGyosyaCd.value = xCd;
	frmMeisai.hidGSyokuzaiCd.value = yCd;
	frmMeisai.hidKigyoCd.value = zCd;
	frmMeisai.hidID.value = xID;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
//-->
</SCRIPT>

<%
	call csSetCookie
	
	Dim aglngFrom			'検索範囲From
	Dim aglngTo				'検索範囲To
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt			'カウンタ
	Dim agstrKensakuNm		'検索条件名称
	Dim agKigyoCode			'検索企業コード
	Dim agintHyoujiKensu	'表示件数
	Dim asGyusya			'業者名	
'' add-sta 2005/07/25 by H.Abe Rev5.7.25 */
	Dim agstrKigyoMTbl()	' 企業リスト配列
	Dim aglngKigyoCount		' 企業検索結果件数
	Dim agintKigyoResult	' 企業検索結果
	Dim agstrHaisoMTbl()	' 配送パターン配列
	Dim aglngHaisoCount		' 配送パターン検索結果件数
	DIm agintHaisoResult	' 配送パターン検索結果
'' add-end 2005/07/25 by H.Abe Rev5.7.25 */
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
'' upd-sta 2005/07/25 by H.Abe Rev5.7.25
		' 企業データを取得
		If afGetKigyoData() = false Then
			Exit Sub
		End If
		' 配送パターンデータを取得
		If afGetHaisoData() = false Then
			Exit Sub
		End If
'' upd-end 2005/07/25 by H.Abe Rev5.7.25

		'HTML文作成
		%>
		<BODY onload="document.frmSearch.txtFrom.focus();
		csChgSecondListValue(frmSearch.selHaiso_L,frmSearch.selKigyouMeisyoList.selectedIndex,null,false,false,valHaiso,txtHaiso,cntHaiso);">
		<CENTER>
			<FORM action="list.asp" method="post" name="frmSearch" target="fraList">
				<INPUT type="hidden" name="hidKensakuHoukou" value="0">
				<INPUT type="hidden" name="hidRcdNumber" value="0">
				<table WIDTH="275px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
				 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>	
				<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
					<TD ALIGN="center"><FONT color=white>業者食材コード</FONT></TD></TR>
				</table>
				<table WIDTH="275px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
				 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
				<tr>
					<td NOWRAP WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
						<font color="white">企業名称</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" >
						<select size="1" id="KigyouMeisyoList" name="selKigyouMeisyoList" style="WIDTH:100%"
						onChange="csChgSecondListValue(frmSearch.selHaiso_L,this.selectedIndex,null,false,false,valHaiso,txtHaiso,cntHaiso);">
						<% Call csMakeList(agstrKigyoMTbl,0,1,0,false,aglngKigyoCount) %>
<!-- del-sta 2005/07/25 by H.Abe Rev5.7.25 -->
<!-- del-end 2005/07/25 by H.Abe Rev5.7.25 -->
						</select></td>	</tr>
				<tr>
					<td NOWRAP WIDTH="80px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
						<font color="white">表示件数</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" >
						<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
						<%	
						for aglngCnt=5 to 25 step 5
							if aglngCnt=cint(agintHyoujiKensu) then	%>
							<option value="<%=aglngCnt%>" selected><%=aglngCnt%></option>
							<%else%>
							<option value="<%=aglngCnt%>"><%=aglngCnt%></option>
							<%end if
						next
						%>
						</select>件</td>	</tr>
				<TR>
					<TD NOWRAP WIDTH=80px bgcolor=<% = MASTER_TABLE_TITLE %>>
						<FONT color=white>コード</FONT></TD>
					<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %> >
						<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 100px" maxlength=13 style="text-align:right">
						～<br>
						<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 100px" maxlength=13 style="text-align:right"></TD></TR>
				<TR>
					<TD NOWRAP WIDTH=80px bgcolor=<% = MASTER_TABLE_TITLE %>>
						<FONT color=white>名称</FONT></TD>
					<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %> >
					＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊</TD></TR>
<!-- add-sta 2005/07/25 by H.Abe Rev5.7.25 -->
				<tr>
					<td nowrap width=80px bgcolor=<% = MASTER_TABLE_TITLE %>>
						<font color="white">配送ﾊﾟﾀｰﾝ</font>
					</td>
					<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" >
						<select size="1" id="selHaiso_L" name="selHaiso_L" style="WIDTH:160px">
							<% Call csMakeList(agstrHaisoMTbl,1,2,0,false,aglngHaisoCount) %>
						</select>
					</td>
				</tr>
<!-- add-end 2005/07/25 by H.Abe Rev5.7.25 -->
		        <tr>
                    <td nowrap width=80px bgcolor=<% = MASTER_TABLE_TITLE %>>
						<font color="white">取扱食材</font>
					</td>
                    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" >
			            <input type="radio" value="0" name="rdoDispExpire" id="rdoDispExpire0" checked><label for="rdoDispExpire0">全て</label>
			            <input type="radio" value="1" name="rdoDispExpire" id="rdoDispExpire1"><label for="rdoDispExpire1">取扱中</label>
			            <input type="radio" value="2" name="rdoDispExpire" id="rdoDispExpire2"><label for="rdoDispExpire2">取扱終了</label>
			        </td>
		        </tr>
				</TABLE>
				<P>
					<INPUT type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px"
					 onclick=" if (afChkSearch()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id=button1 name=button1>
					<INPUT type="button" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id=reset1 name=reset1 onclick="reset();document.frmSearch.selHaiso_L.selectedIndex = 0"></FORM></CENTER>
		</BODY>
		</HTML>
		<%
		exit sub
	end if
	

'	if Request("txtFrom")="" then
'		aglngFrom = 0
'	else
		aglngFrom = Request("txtFrom")
'	end if
'	if Request("txtTo")="" then
'		aglngTo = 9999999999999
'	else
		aglngTo = Request("txtTo")
'	end if
	if Request("txtKana")="" then
		agstrKensakuNm = ""
	else
		agstrKensakuNm = Request("txtKana")
	end if
	agKigyoCode = Request("selKigyouMeisyoList")
	asGyusya = Session("wk_ComCD")

	
	'SQL文
	xStr = "select M_業者企業食材.業者CD,M_業者企業食材.業者食材CD,M_業者企業食材.企業CD"
	xStr = xStr & " ,M_業者企業食材.業者食材名称,M_企業.企業略称,M_業者企業食材.食材ID"
	xStr = xStr & " from M_業者企業食材,M_企業 where "
	xStr = xStr & "M_業者企業食材.業者CD = " & asGyusya
'' upd-sta 2005/07/25 by H.Abe Rev5.7.25
	if agKigyoCode <> "0" then
''	if agKigyoCode <> "noSelect" then
'' upd-end 2005/07/25 by H.Abe Rev5.7.25
		xStr = xStr & " AND M_業者企業食材.企業CD = " & agKigyoCode
	end if 
	'追加 yamamura----s  2001/05/15
	if aglngFrom<>"" then
		xStr = xStr & " AND M_業者企業食材.業者食材CD >= '" & aglngFrom & "'"
	end if
	if aglngTo<>"" then
		xStr = xStr & " AND M_業者企業食材.業者食材CD <= '" & aglngTo & "'"
	end if
	'追加 yamamura----e  2001/05/15
	
'	xStr = xStr & " AND M_業者企業食材.業者食材CD >= '" & aglngFrom & "' and M_業者企業食材.業者食材CD <= '" & aglngTo  & "' "
	if agstrKensakuNm <> "" then
		xStr = xStr & " and M_業者企業食材.業者食材名称 like '%" & agstrKensakuNm  & "%'"
	end if

'' add-sta 2005/07/25 by H.abe Rev5.7.25
	If Request("selHaiso_L") <> "-1" Then
		xStr = xStr & " AND M_業者企業食材.配送パターンCD = " & Request("selHaiso_L")
	End If
'' add-end 2005/07/25 by H.abe Rev5.7.25

	xStr = xStr & " AND M_業者企業食材.企業CD = M_企業.企業CD" 

    '取扱食材
    Select Case Request.Form("rdoDispExpire")
    Case "1"    '取扱中
        xStr = xStr & " AND M_業者企業食材.取扱終了日 >= CONVERT(VARCHAR, GETDATE(), 111)"
    Case "2"    '取扱終了
        xStr = xStr & " AND M_業者企業食材.取扱終了日 < CONVERT(VARCHAR, GETDATE(), 111)"
    End Select

	xStr = xStr & " order by M_業者企業食材.業者CD,M_業者企業食材.企業CD,M_業者企業食材.業者食材CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'エラー時の処理
		Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf210")
		call asErrorHTML
	case else
	'HTML文作成
		call asEdithtml
	end select
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名	 : Sub asEdithtml() 
'*  版数	     : 001
'*  機能概要	 : 検索データ表示HTML文作成
'*  引数		 : 無し
'*  戻り値	 : 無し
'*  備考		 :
'*  更新履歴	 : 2001/03/16 Ver 001 版数を001とする  by 白石
'*  更新履歴	 : Rev 11.12.20 検索条件に取扱食材追加 by 田坂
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
		<TABLE WIDTH=240px ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
					onclick=frmBeforedata.submit();></TD>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
					onclick=frmNextdata.submit();></TD></TR>
		</TABLE>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<!--戻るボタン用フォーム-->
	<FORM action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="selKigyouMeisyoList" value=<% = agKigyoCode %>>
		<INPUT type="hidden" name="hidKensakuHoukou" value=2>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrKensakuNm %>>
		<input type="hidden" name="selHaiso_L" value=<% = Request("selHaiso_L") %>>
		<input type="hidden" name="rdoDispExpire" value=<% = Request.Form("rdoDispExpire") %>>
	</FORM>
	<!--次ボタン用フォーム-->
	<FORM action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="selKigyouMeisyoList" value=<% = agKigyoCode %>>
		<INPUT type="hidden" name="hidKensakuHoukou" value=1>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrKensakuNm %>>
		<input type="hidden" name="selHaiso_L" value=<% = Request("selHaiso_L") %>>
		<input type="hidden" name="rdoDispExpire" value=<% = Request.Form("rdoDispExpire") %>>
	</FORM>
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
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 白石
'************************************************************************
	Dim		agKigyoBk
	Dim		agstrSyokuCd
	%>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center">
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %> height=15px>
			<FONT color=white>件数：</FONT>
			<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
			<FONT color=white>
			件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ)</FONT></TD></TR>
	</TABLE>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
		<TD width=45% height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>コード</FONT></TD>
		<TD width=55% height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>業者食材名称</FONT></TD></TR>
	<%
	aglngCnt = 0
	agKigyoBk = 0
	Do until aglngCnt > ubound(agstrTblData,2) 
		if agstrTblData(4,aglngCnt) <> agKigyoBk then		
%>
			<TR bgcolor=<% = MASTER_TABLE_SUBFIELD %>>
				<!--企業名称-->
				<TD height=15px colspan = 2><% = agstrTblData(4,aglngCnt) %></TD>
			</TR>
<%			agKigyoBk = agstrTblData(4,aglngCnt)
		end if
		
		if rtrim(agstrTblData(1,aglngCnt)) = "" or isnull(agstrTblData(1,aglngCnt)) then
			agstrSyokuCd = "未入力"
		else
			agstrSyokuCd = rtrim(agstrTblData(1,aglngCnt))
		end if
%>
		<TR bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!--業者食材CD-->
			<TD align=right>&nbsp;<a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt) %>,'<% = agstrTblData(1,aglngCnt) %>',<% = agstrTblData(2,aglngCnt) %>,<% = agstrTblData(5,aglngCnt) %>);frmMeisai.submit();"><% = agstrSyokuCd %></a></TD>
			<!--業者食材名称-->
			<TD align=left>&nbsp;<a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt) %>,'<% = agstrTblData(1,aglngCnt) %>',<% = agstrTblData(2,aglngCnt) %>,<% = agstrTblData(5,aglngCnt) %>);frmMeisai.submit();"><% = rtrim(agstrTblData(3,aglngCnt)) %></a></TD></TR>
		<%
		aglngCnt = aglngCnt + 1
	Loop
	%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidID">
			<input type="hidden" name="hidGyosyaCd">
			<input type="hidden" name="hidKigyoCd">
			<input type="hidden" name="hidGSyokuzaiCd">
			<input type="hidden" name="submitFlg"></form>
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
'*  更新履歴	 : 2001/03/16 Ver 001 版数を001とする  by 白石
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
'*  更新履歴	 : 2001/03/16 Ver 001 版数を001とする  by 白石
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
'*  更新履歴	 : 2001/03/16 Ver 001 版数を001とする  by 白石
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

<!-- add-sta 2005/07/25 by H.Abe Rev5.7.25 -->
<%
Function afGetKigyoData()
'************************************************************************
'*  関数名　　: Function afGetKigyoData() 
'*  版数　　　: 001
'*  機能概要　: 企業データ取得処理
'*  引数　　　: 無し
'*  戻り値　　: true: 正常, false: 異常
'*  備考　　　:
'*  更新履歴  : 2005/07/25 Rev.5.7.25 配送パターン追加対応 by 安倍
'*			  : 2010/08/05 Rev10.8.5 ｴﾗｰ時ﾛｸﾞを追加 by 神田
'************************************************************************
	Dim xSql
	afGetKigyoData = false

	xSql = "SELECT M_企業選択.企業CD,M_企業.企業略称 "
	xSql = xSql & " FROM M_企業 INNER JOIN M_企業選択 ON "
	xSql = xSql & " M_企業.企業CD=M_企業選択.企業CD "
	xSql = xSql & " WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD")
	xSql = xSql & " UNION ( SELECT 0, '選択無し' FROM M_企業選択 ) "
	xSql = xSql & " ORDER BY M_企業選択.企業CD"

	' 検索データを取得
	agintKigyoResult = cfMkArraySearchData(xSql, aglngKigyoCount, agstrKigyoMTbl, true)

	Select Case agintKigyoResult
		Case SQL_DATA_NONE, SQL_DATA_DEL
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetKigyoData(list.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmf210")
			Exit Function
	End Select

	afGetKigyoData = true
End Function

Function afGetHaisoData()
'************************************************************************
'*  関数名　　: Function afGetHaisoData() 
'*  版数　　　: 001
'*  機能概要　: 配送パターンデータ取得処理
'*  引数　　　: 無し
'*  戻り値　　: true: 正常, false: 異常
'*  備考　　　:
'*  更新履歴  : 2005/07/25 Rev.5.7.25 配送パターン追加対応 by 安倍
'*			  : 2010/08/05 Rev10.8.5 ｴﾗｰ時ﾛｸﾞを追加 by 神田
'************************************************************************
	Dim xSql
	afGetHaisoData = false

	' データ取得用クエリを作成
	xSql = " SELECT M_企業.企業CD "
	xSql = xSql & ", M_仕入先配送パターン.配送パターンCD "
	xSql = xSql & ", M_仕入先配送パターン.配送パターン名称 "
	xSql = xSql & " FROM M_仕入先配送パターン "
	xSql = xSql & " INNER JOIN M_企業 ON "
	xSql = xSql & " M_企業.企業CD = M_仕入先配送パターン.企業CD "
	xSql = xSql & " WHERE M_仕入先配送パターン.仕入先CD = " & Session("wk_ComCD")
	xSql = xSql & " UNION ( SELECT 企業CD, 0, '基本配送' FROM M_企業選択 "
	xSql = xSql & " WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD") & ") "
	xSql = xSql & " UNION ( SELECT 企業CD, -1, '選択無し' FROM M_企業選択 "
	xSql = xSql & " WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD") & ") "
	xSql = xSql & " UNION ( SELECT 0, 0, '基本配送' FROM M_企業選択 )"
	xSql = xSql & " UNION ( SELECT 0, -1, '選択無し' FROM M_企業選択 )"
	xSql = xSql & " ORDER BY M_企業.企業CD ASC, "
	xSql = xSql & " M_仕入先配送パターン.配送パターンCD ASC "

	' 検索データを取得
	agintHaisoResult = cfMkArraySearchData(xSql, aglngHaisoCount, agstrHaisoMTbl, true)

	Select Case agintHaisoResult
		Case SQL_DATA_NONE, SQL_DATA_DEL
			Exit Function
		Case SQL_NG
			Call csOutputLogTxt(Err.Number, "afGetHaisoData(list.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmf210")
			Exit Function
	End Select

	' 子リストボックスVALUE JavaScript格納配列名を設定
	cgstrSecondValueNm = "valHaiso"
	' 子リストボックスTEXT JavaScript格納配列名を設定
	cgstrSecondTextNm  = "txtHaiso"
	' 子リストボックスCOUNT JavaScript格納配列名を設定
	cgstrSecondCountNm = "cntHaiso"

	Call csChgSecondListValue

	' 企業CDリストを親に設定
	Call csMoveArray(agstrKigyoMTbl, cgintFirst)
	' 配送パターンCDリストを子に設定
	Call csMoveArray(agstrHaisoMTbl, cgintSecond)
	' 親子関係を作成
	Call csMakeSecondArray(agintHaisoResult, aglngKigyoCount, 0, 0, 1, 2)

	afGetHaisoData = true
End Function
%>
<!-- add-end 2005/07/25 by H.Abe Rev5.7.25 -->
