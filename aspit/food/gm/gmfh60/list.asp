<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: メーカ選択マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2011/03/23 Ver 001 版数を001とする  by 樋野
'************************************************************************

	Dim agStrFrom			'検索範囲From
	Dim agStrTo				'検索範囲To
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim agStrTotalData		'検索データ
	Dim agstrResultFlg      '検索結果フラグ
	Dim i				    'カウンタ
	Dim agstrKensakuNm		'検索条件名称
	Dim agintHyoujiKensu	'表示件数
	Dim agStrKensakuData	'検索データ
	Dim agstrKensakuFlg		'検索結果フラグ
	Dim agstrKensakuCnt		'検索件数
	Dim agstrShireCsv		'仕入先データCSV
	Dim agstrWhereFlg
	Dim agstrShireCd		'仕入先CD
	Dim agstrShireNm		'仕入先名
	Dim agstrButuCd			'物流ｾﾝﾀｰCD
	Dim agstrButuNm			'物流ｾﾝﾀｰ名
	Dim agstrEigyoCd		'営業所CD
	
	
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
		call csSetCookie
		%>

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
			//桁数チェック
			if (csFuncNumcompare(document.frmSearch.txtFrom,document.frmSearch.txtTo)==false){return false;}
			//名称検索SQLチェック
			if (csFuncChkSQL(document.frmSearch.txtKana)==false){return false;}
			return true;
		}
		//表示件数セット
		function asSetCookie(apintKensu)
		{
			parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
			csSetCookie("DefaultKensu",apintKensu);
		}
		//メーカー選択時にASPITメーカーCDをコマンド画面のフォームに送る
		function afDataSend(xScd,xSnm,xBcd,xBnm,xEcd,xEnm,xChk)
		{
			//明細表示用
			frmMeisai.hidShireCd.value = xScd;
			frmMeisai.hidShireNm.value = xSnm;
			frmMeisai.hidButuCd.value = xBcd;
			frmMeisai.hidButuNm.value = xBnm;
			frmMeisai.hidEigCd.value = xEcd;
			frmMeisai.hidEigNm.value = xEnm;
			frmMeisai.hidChkUmu.value = xChk;
		}
		<% call csFuncIsNumeric() %>
		<% call csFuncToHankaku() %>
		<% call csFuncNumcompare() %>
		<% call csFuncChkSQL() %>
		history.forward();	//ブラウザの戻るボタンを無効化
		//-->
		</SCRIPT>
		</HEAD>
		<BODY onload="document.frmSearch.txtFrom.focus();">
			<CENTER>
					<FORM action="list.asp" method="post" name="frmSearch" target="fraList">
					<INPUT type="hidden" name="hidKensakuHoukou" value="0">
					<INPUT type="hidden" name="hidRcdNumber" value="0">
					<table WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
						   bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
						<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
							<TD ALIGN="center">
								<FONT color=white>物流センター検索</FONT>
							</TD>
						</TR>
					</TABLE>
					<table WIDTH="240px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
						   bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
						<tr>
							<td NOWRAP WIDTH="55px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
								<font color="white">表示件数</font>
							</td>
							<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" >
								<select size="1" id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
									<%'■表示件数に応じて表示レコード数を選択■%>
									<%
									for i=5 to 25 step 5
										if i=cint(agintHyoujiKensu) then
									%>
										<option value="<%=i%>" selected><%=i%></option>
									<%
										else
									%>
										<option value="<%=i%>"><%=i%></option>
									<%
										end if
									next
									%>
								</select>件
							</td>
						</tr>
						<TR>
							<TD NOWRAP WIDTH=55px bgcolor=<% = MASTER_TABLE_TITLE %>>
								<FONT color=white>コード</FONT>
							</TD>
							<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %>>
								<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength=4 style="text-align:right">
								～
								<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength=4 style="text-align:right">
							</TD>
						</TR>
						<TR>
							<TD NOWRAP WIDTH=55px bgcolor=<% = MASTER_TABLE_TITLE %>>
								<FONT color=white>名称</FONT>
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
	
	'営業所検索
	agstrWhereFlg = 0
	if Request("txtFrom")<>"" then
		agStrFrom = Request("txtFrom")
		agstrWhereFlg = 1
	end if
	if Request("txtTo")<>"" then
		agStrTo = Request("txtTo")
		agstrWhereFlg = 1
	end if
	if Request("txtKana")="" then
		agstrKensakuNm = ""
	else
		agstrKensakuNm = Request("txtKana")
		agstrWhereFlg = 1
	end if
	
	xStr = " select * "
	xStr = xStr & "FROM ( " 
	xStr = xStr & "SELECT "
	xStr = xStr & "  M_物流ｾﾝﾀｰ営業所関連.仕入先CD AS TBL仕入先CD,"
	xStr = xStr & "  M_企業仕入先.仕入先略称 AS TBL仕入先略称,"
	xStr = xStr & "  M_物流ｾﾝﾀｰ営業所関連.物流ｾﾝﾀｰCD AS TBL物流ｾﾝﾀｰCD,"
	xStr = xStr & "  M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称 AS TBL物流ｾﾝﾀｰ名称,"
	xStr = xStr & "  M_物流ｾﾝﾀｰ営業所関連.営業所CD AS TBL営業所CD,"
	xStr = xStr & "  M_仕入先営業所.営業所名称 AS TBL営業所名称,"
	xStr = xStr & "  CASE WHEN M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD IS NOT NULL "
	xStr = xStr & "       THEN '有' "
	xStr = xStr & "       ELSE '　' "
	xStr = xStr & "  END AS TBLﾁｪｯｸ"
	xStr = xStr & "  FROM M_物流ｾﾝﾀｰ営業所関連 "
	xStr = xStr & "  LEFT JOIN M_物流ｾﾝﾀｰ営業所店舗関連 "
	xStr = xStr & "  ON M_物流ｾﾝﾀｰ営業所関連.仕入先CD   = M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD   AND "
	xStr = xStr & "     M_物流ｾﾝﾀｰ営業所関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD AND "
	xStr = xStr & "     M_物流ｾﾝﾀｰ営業所関連.営業所CD   = M_物流ｾﾝﾀｰ営業所店舗関連.営業所CD "
	xStr = xStr & "  LEFT JOIN M_物流ｾﾝﾀｰ "
	xStr = xStr & "  ON M_物流ｾﾝﾀｰ営業所関連.仕入先CD   = M_物流ｾﾝﾀｰ.仕入先CD AND "
	xStr = xStr & "     M_物流ｾﾝﾀｰ営業所関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD "
	xStr = xStr & "  INNER JOIN (SELECT * FROM M_企業仕入先 WHERE M_企業仕入先.企業CD = " & Session("wk_ComCD") & ") AS M_企業仕入先 "
	xStr = xStr & "  ON M_物流ｾﾝﾀｰ営業所関連.仕入先CD = M_企業仕入先.仕入先CD "	
	xStr = xStr & "  LEFT JOIN M_仕入先営業所 "
	xStr = xStr & "  ON M_物流ｾﾝﾀｰ営業所関連.仕入先CD   = M_仕入先営業所.仕入先CD AND "
	xStr = xStr & "     M_物流ｾﾝﾀｰ営業所関連.営業所CD   = M_仕入先営業所.営業所CD "
	if agstrWhereFlg = 1 then
		agstrWhereFlg = 0
		xStr = xStr & "WHERE "
		if CStr(Request("txtFrom")) <> "" then
			xStr = xStr & " M_物流ｾﾝﾀｰ営業所関連.物流ｾﾝﾀｰCD >= " & agStrFrom & " "
			agstrWhereFlg = 1
		end if
		if CStr(Request("txtTo")) <> "" then
			if agstrWhereFlg = 1 then
				xStr = xStr & " AND "
			end if
			xStr = xStr & " M_物流ｾﾝﾀｰ営業所関連.物流ｾﾝﾀｰCD <= " & agStrTo   & " "
			agstrWhereFlg = 1
		end if
		if agstrKensakuNm <> "" then
			if agstrWhereFlg = 1 then
				xStr = xStr & " AND "
			end if
			xStr = xStr & " M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称 like '%" & agstrKensakuNm & "%'"
		end if
	end if
	xStr = xStr & " ) AS WK_TBL "
	xStr = xStr & " GROUP BY TBL仕入先CD,TBL仕入先略称,TBL物流ｾﾝﾀｰCD,TBL物流ｾﾝﾀｰ名称,TBL営業所CD,TBL営業所名称,TBLﾁｪｯｸ "
	xStr = xStr & " ORDER BY TBL仕入先CD,TBL物流ｾﾝﾀｰCD,TBL営業所CD "
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,agStrTotalData,agstrTblData,true)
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
		Call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfh60")	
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
'*  更新履歴　: 2011/03/23 Ver 001 版数を001とする  by 樋野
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
	end select%>
	
	<SCRIPT Language="JavaScript">
	<!--
	//メーカー選択時にASPITメーカーCDをコマンド画面のフォーム(ShiiresakiCd)に送る
		function afDataSend(xScd,xSnm,xBcd,xBnm,xEcd,xEnm,xChk)
		{
			//明細表示用
			frmMeisai.hidShireCd.value = xScd;
			frmMeisai.hidShireNm.value = xSnm;
			frmMeisai.hidButuCd.value = xBcd;
			frmMeisai.hidButuNm.value = xBnm;
			frmMeisai.hidEigCd.value = xEcd;
			frmMeisai.hidEigNm.value = xEnm;
			frmMeisai.hidChkUmu.value = xChk;
		}
	<% call csFuncIsNumeric() %>
	<% call csFuncToHankaku() %>
	<% call csFuncNumcompare() %>
	<% call csFuncChkSQL() %>
	history.forward();	//ブラウザの戻るボタンを無効化
	//-->
	</SCRIPT>
	<HTML>
	<HEAD>
	<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</HEAD>
		
	<BODY>
<%
	if agstrResultFlg <> BUTTON_NONE then
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();">
				</TD>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();">
				</TD>
			</TR>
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
		<input type="hidden" name="txtFrom" value=<% = agStrFrom %>>
		<input type="hidden" name="txtTo" value=<% = agStrTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrKensakuNm %>>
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
'*  更新履歴　: 2011/03/23 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim i


	%>
	<table WIDTH="300px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		   bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center">
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %>>
			<FONT color=white>件数：</FONT>
			<FONT color=white><STRONG><% = agStrTotalData %></STRONG></FONT>
			<FONT color=white>
			件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (agStrTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
			</FONT>
		</TD>
	</TR>
	</TABLE>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="300px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
		<TD width=90px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
			<FONT color=white>仕入先ｺｰﾄﾞ</FONT>
		</TD>
		<TD width=210px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %> colspan="2">
			<FONT color=white>仕入先名</FONT>
		</TD>
	</TR>
	<TR>
		<TD width=90px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
			<FONT color=white>物流ｾﾝﾀｰｺｰﾄﾞ</FONT>
		</TD>
		<TD width=210px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %> colspan="2">
			<FONT color=white>物流ｾﾝﾀｰ名</FONT>
		</TD>
	</TR>
	<TR>
		<TD width=90px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
			<FONT color=white>営業所ｺｰﾄﾞ</FONT>
		</TD>
		<TD width=150px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
			<FONT color=white>営業所名</FONT>
		</TD>
		<TD width=60px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>>
			<FONT color=white>店舗設定</FONT>
		</TD>
	</TR>

	<%
	i = 0
	Do until i > ubound(agstrTblData,2) 
		if clng(agstrShireCd)<>clng(agstrTblData(0,i)) then	'仕入先CD変更
			agstrShireCd=clng(agstrTblData(0,i))	'仕入先CD
			agstrButuCd=clng(agstrTblData(2,i))		'物流ｾﾝﾀｰCD
			agstrEigyoCd=clng(agstrTblData(4,i))	'営業所CD
		%>
			<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
				<td align=right><%=agstrTblData(0,i)%></td>
				<td  colspan="2"><%=agstrTblData(1,i)%></td>
			</tr>
			<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
				<td align=right><%=agstrTblData(2,i)%></td>
				<td  colspan="2"><%=agstrTblData(3,i)%></td>
			</tr>
		<% else %>
			<%if clng(agstrButuCd)<>clng(agstrTblData(2,i)) then %>		
				<% agstrButuCd=clng(agstrTblData(2,i))%>
					<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
						<td  align=right><%=agstrTblData(2,i)%></td>
						<td  colspan="2"><%=agstrTblData(3,i)%></td>
					</tr>	
					<% 'else %>	
			 <% end if %>	
	   <% end if %>
		<TR bgcolor=<% = MASTER_TABLE_FIELD %>>

			<!--営業所CD-->
			<TD width=90px align=right>
				<a href="javascript:afDataSend(<% = agstrTblData(0,i) %>,<% = "'" & agstrTblData(1,i) & "'" %>,<% =  agstrTblData(2,i)  %>,<% = "'" & agstrTblData(3,i) & "'" %>,<% =  agstrTblData(4,i) %>,<% = "'" & agstrTblData(5,i) & "'" %>,<% = "'" & agstrTblData(6,i) & "'" %>);frmMeisai.submit();">
					<% = cfSetSpace(agstrTblData(4,i)) %>
				</a>
			</TD>
			<!--営業所名-->
			<TD width=150px style="word-break:break-all;">
				<a href="javascript:afDataSend(<% = agstrTblData(0,i) %>,<% = "'" & agstrTblData(1,i) & "'" %>,<% =  agstrTblData(2,i)  %>,<% = "'" & agstrTblData(3,i) & "'" %>,<% =  agstrTblData(4,i) %>,<% = "'" & agstrTblData(5,i) & "'" %>,<% = "'" & agstrTblData(6,i) & "'" %>);{frmMeisai.submit();}">
					<%	=  cfSetSpace(agstrTblData(5,i)) %>
				</a>
			</TD>
			<!--店舗設定-->
			<TD width=60px align=center style="word-break:break-all;">
				<a href="javascript:afDataSend(<% = agstrTblData(0,i) %>,<% = "'" & agstrTblData(1,i) & "'" %>,<% =  agstrTblData(2,i)  %>,<% = "'" & agstrTblData(3,i) & "'" %>,<% =  agstrTblData(4,i) %>,<% = "'" & agstrTblData(5,i) & "'" %>,<% = "'" & agstrTblData(6,i) & "'" %>);{frmMeisai.submit();}">
					<%if agstrTblData(6,i) <> "" then%>
						<%	= cfSetSpace(agstrTblData(6,i)) %>
					<%end if%>
				</a>
			</TD>
		</TR>
		<%
		i = i + 1
	Loop
	%>
	<!--企業表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai">
		<input type="hidden" name="hidPhase" value="0">  
		<input type="hidden" name="hidPageHoukou" value="0">
		<input type="hidden" name="hidRecNum" value="0">
		<input type="hidden" name="hidSentakuChk">
		<input type="hidden" name="hidShireCd">
		<input type="hidden" name="hidShireNm">
		<input type="hidden" name="hidButuCd">
		<input type="hidden" name="hidButuNm">
		<input type="hidden" name="hidEigCd">
		<input type="hidden" name="hidEigNm">
		<input type="hidden" name="hidChkUmu">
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
'*  更新履歴　: 2011/03/23 Ver 001 版数を001とする  by 樋野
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
'*  更新履歴　: 2011/03/23 Ver 001 版数を001とする  by 樋野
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
'*  更新履歴　: 2011/03/23 Ver 001 版数を001とする  by 樋野
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
			<strong>
				<font color="red">データベースエラー<br>(管理者に問い合わせてください)</font>
			</strong>
			<p>
			<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
				<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
				<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
			</FORM>
		</CENTER>
	</body>
	</html>
	<%
end sub
%>