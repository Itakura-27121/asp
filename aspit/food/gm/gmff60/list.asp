<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を作成
'*  備考　　　　　:
'*  更新履歴　    : 2009/02/12 Ver 001 版数を001とする  by 片平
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


//検索内容のチェック
function afChkSearch()
{	

	//大小比較チェック
	<% csDatecompare "document.frmSearch.TaishoFrom_Year","document.frmSearch.TaishoFrom_Month","document.frmSearch.TaishoFrom_Day","document.frmSearch.TaishoTo_Year","document.frmSearch.TaishoTo_Month","document.frmSearch.TaishoTo_Day" %>


	//全角から半角へ変更(txtFrom)
	<% csToHankaku "document.frmSearch.txtFrom" %>
	//数値チェック(txtFrom)
	<% csIsNumeric "document.frmSearch.txtFrom" %>
	//全角から半角へ変更(txtTo)
	<% csToHankaku "document.frmSearch.txtTo" %>
	//数値チェック(txtTo)
	<% csIsNumeric "document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmSearch.txtFrom","document.frmSearch.txtTo" %>
	
	//名称桁数チェック
	<% csChkLength "document.frmSearch.txtKana","50" %>	
	
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtKana" %>
	

	return true;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmkensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}

//店舗データ選択時に店舗CD,表示年月日を送る
function afDataSend(xCd,ymd)
{
	//明細表示用
	frmMeisai.hidTenCd.value = xCd;
	//明細表示用
	frmMeisai.hidHyojiYmd.value = ymd;	
}

-->
</script>


<%
	call csSetCookie

	Dim agstrTenpoMData()			'店舗Mデータ
	Dim aglngFrom					'検索範囲From
	Dim aglngTo						'検索範囲To
	Dim agstrTblData()				'検索結果データ
	Dim aglngRcdNum					'レコードナンバー
	Dim aglngTotalData				'検索データ総数
	Dim agstrResultFlg      		'検索結果フラグ
	Dim aglngCunt					'カウンタ
	Dim agstrKensakuNm				'検索条件名称
	Dim agstrFromYYYY				'検索表示年月FROM
	Dim agstrFromMM
	Dim agstrToYYYY					'検索表示年月To	
	Dim agstrToMM	
	Dim agstrKensakuTenpoNm			'店舗名称  
	Dim agintHyoujiKensu        	'表示件数
	Dim aglngTenpoCd				'部門CD
	Dim aglngCnt_i					'カウンタ
	Dim agCnt_i						'カウンタ	
	Dim agYYYY_i					'開始年	
	Dim agMM_i					    '開始月
	Dim agYYYY_i_end				'終了年	
	Dim agMM_i_emd					'終了月
    Dim xIdx			        	'ループカウンタ
   	Dim aplngDateTo             	'表示年月(To)年月算出用 
	Dim aglngKigyoCd				'引継企業コード
	Dim agblnResultFlg				'検索結果フラグ
	Dim agintTenpoKubun				'ユーザー店舗の店舗区分     
	Dim aglngTenpoTotalData			'店舗マスタ取得件数
	Dim aglngShiiresakiTotalData	'仕入先マスタ取得件数    
    
	Const agSHORI_TENPO = 0			'店舗処理時
	Const agSHORI_HONBU = 1			'本部処理時    
    
	'メイン
	call asMain
	
    'データベース接続解除
	call cfCloseDatabase	

Sub asMain()

	Dim apstrTenpoM()				'店舗区分取得用配列

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = clng(Session("wk_BrcCD"))

	'データベース接続
	if not cfConnectDatabase then
		call csOutputLogTxt(err.number, "asMain(list.asp):ﾃﾞｰﾀﾍﾞｰｽ接続ｴﾗｰ" &  err.Description, "Error","gmff60")
		call asErrorHTML
		exit sub
	end if	

	'ユーザー店舗CDの店舗区分を取得
	xStr ="select 店舗区分,店舗名称 From M_店舗"
	if Session("WK_BrcName") = "選択なし" then
		xStr = xStr & " where M_店舗.企業CD = " & aglngKigyoCd
	else
		xStr = xStr & " where M_店舗.企業CD = " & aglngKigyoCd & " and M_店舗.店舗CD = " & aglngTenpoCd  
	end if	

	agblnResultFlg = cfMkArraySearchData(xStr,aglngTotalData,apstrTenpoM,false)
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		call asNullHTML
		exit sub
	case SQL_NG
		'Dbエラー時処理
		call csOutputLogTxt(err.number, "asMain(list.asp):【SQL】(" & xStr & ") " &  err.Description, "Error","gmff60")
		call asErrorHTML		
		exit sub		
	end select

	'ユーザー店舗名称セット
	agintTenpoKubun = cint(apstrTenpoM(0,0))

	'閉店対応
    if Session("WK_BrcName") = "選択なし" or agintTenpoKubun = "1" then
    
		'ユーザー店舗CDの店舗区分を取得()
		xStr ="SELECT 店舗区分,店舗名称"
		xStr = xStr & " From M_店舗 LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xStr = xStr & " where (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) else '9999/99/99' end)>='" & afGetudoDate & "'"
		if Session("WK_BrcName") = "選択なし" then
			xStr = xStr & " and M_店舗.企業CD = " & aglngKigyoCd
		else
			xStr = xStr & " and M_店舗.企業CD = " & aglngKigyoCd & " and M_店舗.店舗CD = " & aglngTenpoCd  
		end if

		agblnResultFlg = cfMkArraySearchData(xStr,aglngTotalData,apstrTenpoM,false)
		select case agblnResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			call asNullHTML
			exit sub
		case SQL_NG
		'Dbエラー時処理
			call csOutputLogTxt(err.number, "asMain(list.asp):【SQL】(" & xStr & ") " &  err.Description, "Error","gmff60")
			call asErrorHTML
			exit sub
		end select

		'店舗区分セット
		agintTenpoKubun = cint(apstrTenpoM(0,0))
		if Session("WK_BrcName") = "選択なし" then
			agintTenpoKubun = 1
		end if

		call csChgSecondListValue

    end if



	'店舗マスタ、仕入先マスタを検索し、データを配列に格納
	if afSelect_TenpoM() = false then exit sub

	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")

			agYYYY_i = Request("TaishoFrom_Year")
			agMM_i = Request("TaishoFrom_Month")
			
		agMM_i_emd = Request("TaishoTo_Month")

	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		'HTML文作成
		%>
		
		
	<body onload="document.frmSearch.selHyoujiKensuList.focus();">
		<center>
		<form action="list.asp" method="post" name="frmSearch" target="fraList">
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="hidRcdNumber" value="0">
		<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
			<td ALIGN="center"><font color="white">店休日検索</font></td></tr>
		</table>
		<table WIDTH="240px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">

<!--表示件数*********************-->
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">表示件数</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
				<%
				for aglngCunt=5 to 25 step 5
					if aglngCunt=cint(agintHyoujiKensu) then
				%>
					<option value="<%=aglngCunt%>" selected><%=aglngCunt%></option>
				<%
					else
				%>
					<option value="<%=aglngCunt%>"><%=aglngCunt%></option>
				<%
					end if
				next
				%>
			</select>件</td></tr>

<!--表示年月*********************-->
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">表示年月</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
<%'年Fromセット%>
			    <select id="TaishoFrom_Year" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px">
<%
		    	for xIdx = DatePart("yyyy",now)-1 to DatePart("yyyy",now)+1
			    	if xIdx = DatePart("yyyy",now) then	'システム年か？%>
			    		<option value="<%=xIdx%>" selected><%=xIdx%></option>
			    	<%else%>
			    		<option value="<%=xIdx%>"><%=xIdx%></option><%
			    	end if			
			    next 
%>
			    </select>年

<%'月Fromセット%>
			    <select id="TaishoFrom_Month" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px">
		    	<%
			    for xIdx = 1 to  12
				    if xIdx = DatePart("m",now) then	'システム月？%>
					    <option value="<%=xIdx%>" selected><%=xIdx%></option>
    				<%else%>
	    				<option value="<%=xIdx%>"><%=xIdx%></option><%
		    		end if			
			    next 
			    %>
			    </select>月
			    <input type="hidden" name="TaishoFrom_Day" value="01">
				<br>
				&emsp;&emsp;&emsp;&emsp;～
				<br>
<%'年Toセット%>
			    <select id="TaishoTo_Year" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px">
<%
                aplngDateTo = dateadd("m",5,now) 'システム日付+5ヶ月
                
		    	for xIdx = DatePart("yyyy",aplngDateTo)-1 to DatePart("yyyy",aplngDateTo)+1
			    	if xIdx = DatePart("yyyy",aplngDateTo) then	'システム年+6ヶ月%>
			    		<option value="<%=xIdx%>" selected><%=xIdx%></option>
			    	<%else%>
			    		<option value="<%=xIdx%>"><%=xIdx%></option><%
			    	end if			
			    next 
%>
			    </select>年

<%'月Toセット%>
			    <select id="TaishoTo_Month" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px">
		    	<%
			    for xIdx = 1 to  12
				    if xIdx = DatePart("m",aplngDateTo) then	'システム月+6ヶ月%>
					    <option value="<%=xIdx%>" selected><%=xIdx%></option>
    				<%else%>
	    				<option value="<%=xIdx%>"><%=xIdx%></option><%
		    		end if			
			    next 
			    %>
			    </select>月
			    <input type="hidden" name="TaishoTo_Day" value="01">
			</td>
	    </tr>

<%
	'店舗処理時は処理を抜ける
	if agintTenpoKubun <> agSHORI_TENPO then 
%>

<!--店舗名***********************-->
		<tr>
			<td nowrap width="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" ><font color="white">店舗名</font></td>
			<td nowrap align="center" width="140px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select size="10" id="GinkoCdList" name="selTenpoList" style="WIDTH:160px" align="center">
				<%
					call csMakeList(agstrTenpoMData,1,1,"NOSELECT",True,10)
				%>	
				</select>
			</td>
		</tr>

<!--コード***********************-->
		<tr id="TenpoCd">
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength="4" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength="4" style="text-align:right"></td></tr>

<!--名称*************************-->
		<tr id="TenpoNm">
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">名称</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊</td></tr>

<%
	else
%>
				<input type="hidden" name="selTenpoList">
				<input type="hidden" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength="4" style="text-align:right">
				<input type="hidden" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength="4" style="text-align:right">
				<input type="hidden" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">
<%
	end if
%>

		</table>
		<p>
			<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick="if (afChkSearch()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="button1">
			<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="reset1">
		</form></center>
	</body>
	</html>
	<%
		exit sub
	end if
	

	if Request("txtFrom")="" then
		aglngFrom = 0
	else
		aglngFrom = Request("txtFrom")
	end if
	if Request("txtTo")="" then
		aglngTo = 9999
	else
		aglngTo = Request("txtTo")
	end if
	if Request("txtKana")="" then
		agstrKensakuNm = ""
	else
		agstrKensakuNm = Request("txtKana")
	end if
	
	if Request("selTenpoList")="NOSELECT" then
		agstrKensakuTenpoNm = ""
	else
		agstrKensakuTenpoNm = Request("selTenpoList")
	end if	
	
	
	if Request("TaishoFrom_Year")="" then
		agstrFromYYYY = 0
	else
		agstrFromYYYY = Request("TaishoFrom_Year")
	end if
	
	if Request("TaishoFrom_Month")="" then
		agstrFromMM = 0
	else
		agstrFromMM = Request("TaishoFrom_Month")
	end if
	
	if Request("TaishoTo_Year")="" then
		agstrToYYYY = 0
	else
		agstrToYYYY = Request("TaishoTo_Year")
	end if	

	if Request("TaishoTo_Month")="" then
		agstrToMM = 0
	else
		agstrToMM = Request("TaishoTo_Month")
	end if		
		
	'SQL文
'	xStr = "select 店舗CD,店舗名称 from M_店舗 where 企業CD = " & Session("WK_ComCD")
	xStr ="SELECT M_店舗.店舗CD,店舗名称"
	xStr = xStr & " From M_店舗 LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " where (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) else '9999/99/99' end)>='" & afGetudoDate & "'"

	xStr = xStr & " and M_店舗.企業CD = " & aglngKigyoCd
		
	if agintTenpoKubun <> agSHORI_HONBU then 
		xStr = xStr & " and M_店舗.店舗CD = " & aglngTenpoCd								'本部以外の場合
	else
	    xStr = xStr & " and M_店舗.店舗CD >= " & aglngFrom & " and M_店舗.店舗CD <= " & aglngTo	'本部の場合
	end if	
	
	if agstrKensakuTenpoNm <> "" then
		xStr = xStr & " and M_店舗.店舗名称 = '" & agstrKensakuTenpoNm & "'" '本部の場合
	end if	
	
	if agstrKensakuNm <> "" then
		xStr = xStr & " and M_店舗.店舗名称 like '%" & agstrKensakuNm & "%'"
	end if

	xStr = xStr & " order by M_店舗.店舗CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,false)
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
	    call csOutputLogTxt(err.number, "asMain(list.asp):【SQL】(" & xStr & ") " &  err.Description, "Error","gmff60")
		call asDelHTML
	case SQL_NG
		call csOutputLogTxt(err.number, "asMain(list.asp):【SQL】(" & xStr & ") " &  err.Description, "Error","gmff60")	
		call asErrorHTML
	case else
	'HTML文作成
		'検索データ総数設定
		call asEdithtml
	end select
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by 片平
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
		<input type="hidden" name="TaishoFrom_Year" value=<% = agstrFromYYYY %>>
		<input type="hidden" name="TaishoFrom_Month" value=<% = agstrFromMM %>>	
		<input type="hidden" name="TaishoTo_Year" value=<% = agstrToYYYY %>>						
		<input type="hidden" name="TaishoTo_Month" value=<% = agstrToMM %>>		
		<INPUT type="hidden" name="hidKensakuHoukou">
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		<input type="hidden" name="selTenpoList" value=>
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
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by 片平
'************************************************************************
Dim aplngCunt
Dim apstrHeitenYYYYMM
Dim apstrTaishoYYYYMM

%>

	<form action="list.asp" method="post" name="frmList">
	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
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
		</font>
		
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="100%" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="40px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗</font></td>
		<td width="150px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店休日</font></td>
		<td width="80px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">設定日数</font></td>
	</tr>

	<%

	aglngCnt_i = 0
	aplngCunt=99999
	Do until aglngCnt_i > ubound(agstrTblData,2) 
		if clng(aplngCunt)<>clng(agstrTblData(0,aglngCnt_i)) then
		
			apstrHeitenYYYYMM = afHeitenDate(agstrTblData(0,aglngCnt_i))	'対象店舗の閉店日取得
			apstrHeitenYYYYMM = left(apstrHeitenYYYYMM,4) & mid(apstrHeitenYYYYMM,6,2)'閉店年月に変換

			if Request("TaishoTo_Year") = "" then '対象年月日が設定されていない場合(=本部以外の場合の初期表示時//当月から６ヵ月デフォルト表示)	
			  'Start 2009/08/17 ﾊﾞｸﾞ修正 by doi
				'agYYYY_i = CInt(left(dateadd("m",6,now),4))
				agYYYY_i = CInt(left(dateadd("m",0,now),4))
			  'End
				agMM_i = CInt(mid(dateadd("m",0,now),6,2))	
			else
				agYYYY_i = CInt(Request("TaishoFrom_Year"))
				agMM_i = CInt(Request("TaishoFrom_Month"))
			end if
			
		
			aplngCunt=clng(agstrTblData(0,aglngCnt_i))
			
			apstrTaishoYYYYMM = CStr(agYYYY_i) + CStr(right("0" & agMM_i,2))
			'対象年月と閉店年月を比較して閉店年月を過ぎていない場合は表示
			if  CDbl(apstrTaishoYYYYMM) =< CDbl(apstrHeitenYYYYMM) then	
	
	%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<!--店舗CD-->		
			<td align="right"><%=agstrTblData(0,aglngCnt_i)%></td>
			<!--店舗名-->
			<td colspan=2><%=agstrTblData(1,aglngCnt_i)%></td>
		</tr>
	<%
			end if	
	%>
		<% else %>	
		
		<%
			
			if Request("TaishoTo_Year") = "" then '対象年月日が設定されていない場合(=本部以外の場合の初期表示時//当月から６ヵ月デフォルト表示)
			  'Start 2009/08/17 ﾊﾞｸﾞ修正 by doi
				'agstrToYYYY = CInt(left(dateadd("m",0,now),4))
				'agYYYY_i = CInt(left(dateadd("m",6,now),4))
				agstrToYYYY = CInt(left(dateadd("m",6,now),4))		
				agYYYY_i = CInt(left(dateadd("m",0,now),4))
			  'End
				agMM_i = CInt(mid(dateadd("m",0,now),6,2))	
				agMM_i_emd = CInt(mid(dateadd("m",5,now),6,2))	
			else
				agstrToYYYY = CInt(Request("TaishoTo_Year"))
				agYYYY_i = CInt(Request("TaishoFrom_Year"))
				agMM_i = CInt(Request("TaishoFrom_Month"))
				agMM_i_emd = CInt(Request("TaishoTo_Month"))
			end if

			agMM_i_emd = agMM_i_emd - 1 '必ず必要
			agMM_i =  agMM_i - 1		'必ず必要
			
			agCnt_i = 0
			Do until agCnt_i > 36 	'max二年24月
			
				agMM_i = agMM_i + 1
				
				if agMM_i = 13 then
				    agMM_i = 1
				    agYYYY_i = agYYYY_i + 1
				end if

				apstrTaishoYYYYMM = CStr(agYYYY_i) + CStr(right("0" & agMM_i,2))
				
				'対象年月と閉店年月を比較して閉店年月を過ぎていない場合は表示
				if  CDbl(apstrTaishoYYYYMM) =< CDbl(apstrHeitenYYYYMM) then

		%>	
		
				<tr bgcolor=<% = MASTER_TABLE_FIELD %>>
					<td width=40px align=right>&nbsp;</td>
					<!--店休日(年月)-->
					<td width=150px align=center><a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt_i) %>,<% = agYYYY_i %><% = agMM_i %>);frmMeisai.submit();"><% = agYYYY_i %>年<% = agMM_i %>月</a></td>
					<!--設定日数-->
					<td width=80px align=center><% = afTenkyubiSetteiNissu(agYYYY_i & "/" & agMM_i,agstrTblData(0,aglngCnt_i)) %></td>
				</tr>
			
		<%
				'対象年月と閉店年月を比較して閉店年月を過ぎると表示しない
		        else
					agCnt_i =36 'Loopを抜けるため必要
				end if	
			
			
			    if agYYYY_i = agstrToYYYY then

					if agMM_i = agMM_i_emd+1 then
					agCnt_i =36 'Loopを抜けるため必要
					end if
			       
			    end if			
			
			agCnt_i = agCnt_i + 1
			Loop
		%>	
			
	<%
		aglngCnt_i = aglngCnt_i + 1
		end if
	Loop
	%>

		</form>
		<!--明細表示-->
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidTenCd">
			<input type="hidden" name="hidHyojiYmd">
		</form>

	</table>
	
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
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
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
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by 片平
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
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by 片平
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
Function afSelect_TenpoM()
'************************************************************************
'*  関数名　　: Function afSelect_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の店舗名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by 片平
'************************************************************************

	afSelect_TenpoM = false

	'店舗処理時は処理を抜ける
	if agintTenpoKubun <> agSHORI_HONBU then 
		afSelect_TenpoM = true
		exit function	
	end if

	'HTML作成		
	xStr ="SELECT M_店舗.店舗CD,M_店舗.店舗名称"
	xStr = xStr & " From M_店舗 LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " where (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) else '9999/99/99' end)>='" & afGetudoDate & "'"
	xStr = xStr & " and M_店舗.企業CD = " & aglngKigyoCd

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,aglngTenpoTotalData,agstrTenpoMData,false)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asNullHTML
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afSelect_TenpoM(list.asp):【SQL】(" & xStr & ") " &  err.Description, "Error","gmff60")	
		call asErrorHTML
		exit function
	end select

	afSelect_TenpoM = true

end Function
%>

<%
function afGetudoDate()
'************************************************************************
'*  関数名　　: function afGetudoDate() 
'*  版数　　　: 001
'*  機能概要　: 閉店店舗非表示対応に伴う月度開始日取得
'*  引数　　　: 無し
'*  戻り値　　: 月度開始日
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by 片平
'************************************************************************
    Dim xTemp
    Dim xTempData()
    Dim xGatsudo
    Dim apstrGatsudoFr
    Dim xGatsudoTo
    
	afGetudoDate = "9999/99/99"
	
	'本日月度の最終日取得(決算日より求める)
	xStr = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & Session("WK_ComCD")
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number,"afGetudoDate(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff60")
		exit function
	case SQL_DATA_NONE
	'存在しない場合
		exit function
	end select

	call csGetGetudo(cfSetDatetime,xTempData(0,0),xTempData(1,0),xGatsudo)                 '月度取得
	call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),apstrGatsudoFr,xGatsudoTo) '月度開始日取得
	
	afGetudoDate = apstrGatsudoFr

End function
%>

<%
function afTenkyubiSetteiNissu(apNengetu,apTenpoCd)
'************************************************************************
'*  関数名　　: function afTenkyubiSetteiNissu() 
'*  版数　　　: 001
'*  機能概要　: 対象年月の店休日日数取得
'*  引数　　　: apNengetu:対象年月
'*  引数　　　: apTenpoCd:対象店舗コード
'*  戻り値　　: 月度開始日
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by 片平
'************************************************************************
    Dim xTemp
    Dim xTempData()
    Dim xGatsu

    afTenkyubiSetteiNissu = 0
	xGatsu = "'" & left(apNengetu,4) & "/" & right("0" & mid(apNengetu,6,2),2) & "'"
	
	'店休日日数取得(年月より求める)
	xStr = "SELECT count(Left(M_店休日.年月日,7)) FROM M_店休日 WHERE  M_店休日.企業CD = " & aglngKigyoCd & " and M_店休日.店舗CD = " & apTenpoCd & " and Left(M_店休日.年月日,7) = " & xGatsu & "  group by Left(M_店休日.年月日,7)"
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number,"afTenkyubiSetteiNissu(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff60")
		exit function
	case SQL_DATA_NONE
		'存在しない場合は0
		afTenkyubiSetteiNissu = 0
	case SQL_SUCCESS
		afTenkyubiSetteiNissu = xTempData(0,0)
	end select


End function
%>


<%
function afHeitenDate(apTenpoCd)
'************************************************************************
'*  関数名　　: function afHeitenDate() 
'*  版数　　　: 001
'*  機能概要　: 閉店店舗非表示対応に伴う閉店日取得
'*  引数　　　: apTenpoCd:店舗CD
'*  戻り値　　: 月度開始日
'*  備考　　　:
'*  更新履歴　: 2009/02/12 Ver 001 版数を001とする  by 片平
'************************************************************************
    Dim xTemp
    Dim xTempData()
    Dim xGatsudo
    Dim xGatsudoTo

	afHeitenDate = "9999/99/99"
	
	'本日月度の最終日取得(決算日より求める)
	xStr = "SELECT (case when M_店舗詳細.ASPITデータ終了日付<>'9999/99/99' then CONVERT(varchar,DATEADD(month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) else '9999/99/99' end) "
	xStr = xStr & " FROM M_店舗詳細,M_企業修正 " 
	xStr = xStr & " WHERE M_店舗詳細.企業CD=" & aglngKigyoCd & " AND M_店舗詳細.店舗CD=" & apTenpoCd
	xStr = xStr & " AND M_店舗詳細.企業CD = M_企業修正.企業CD" 
	
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number,"afHeitenDate(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff60")
		exit function
	end select

	afHeitenDate = xTempData(0,0)

End function
%>