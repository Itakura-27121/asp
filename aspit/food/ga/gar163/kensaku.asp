<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : kensaku.asp
'*  版数            : 001
'*  機能概要        : 検索画面を表示
'*  備考            :
'*  更新履歴        : 2010/03/05 Ver 10.3.5 SVR機能対応(gar160より流用)  by 後藤
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
'変数宣言
'Dim aglngKigyoCd				'所属企業ｺｰﾄﾞ
Dim aplngSvrKigyoCd				'SVR企業CD(ﾛｸﾞｵﾝ企業)
Dim apstrSvrUserId				'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)

Dim aplngTenpoCd				'店舗ｺｰﾄﾞ
Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSysDate				'ｼｽﾃﾑ日付
Dim agstrDateN_F				'対象期間FROM
Dim agstrDateN_T				'対象期間TO
Dim agstrDateG_F				'対象期間月度FROM
Dim agstrDateG_T				'対象期間月度TO
Dim agstrKessanD				'決算日
Dim agstrKessanM				'決算月
Dim agintIndex					'ｶｳﾝﾀ
Dim agintMeisaiCnt	
Dim agintKBN					'店舗区分
Dim agstrTenpoDataTbl()			'店舗保存配列
Dim agstrTenpoDataCnt			'店舗保存配列・件数
Dim agstrTenpoData				'全店舗ｺｰﾄﾞ格納文字列
dim agintNendoFlg
dim agstrNendo
dim agintGetudoFlg
dim agstrGetudo
dim agblnResultFlg				'結果ﾌﾗｸﾞ 
Dim agstrFirst()
Dim agstrReFirst()
Dim agstrDefYear				'システム日付-xTemp日(年)
Dim agstrDefMonth				'システム日付-xTemp日(月)
Dim agstrDefDay					'システム日付-xTemp日(日)

'2006/05/22 Ver 6.5.26 by T.Yoshimura----BEGIN
Const WIDTH_TABLE_FRMKENSAKU = "685px"
Const WIDTH_TD_CELL1 = "65px"
Const WIDTH_TD_CELL2 = "230px"
Const WIDTH_TD_CELL3 = "65px"
'2006/05/22 Ver 6.5.26 by T.Yoshimura----END
Dim apstrZeinuki

Dim apstrKitenbi		        '基点日
Dim apintFcKubun		        'FC区分
Dim apintLength		            '店舗ｺｰﾄﾞ長
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--
	var apFlg;
	//ﾌﾞﾗｳｻﾞの戻るﾎﾞﾀﾝを無効化
	history.forward();
	var subWin;
	//ｳｲﾝﾄﾞｳを閉じる
	function asWindowChk()
	{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
	}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}

-->
</script>
</head>

<%
	call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名      : Sub asMain() 
'*  版数        : 001
'*  機能概要    : ﾒｲﾝ処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/09/27 Ver 001 版数を001とする  by 中本
'*          　  : 2009/06/08 Rev 9.6.8  FC区分/店舗コード長追加 by 北原
'*          　  : 2010/03/05 Rev 10.3.5 SVR機能対応 by 後藤
'************************************************************************
	
'	aglngKigyoCd   = Session("wk_ComCD")
	aplngTenpoCd = Session("wk_BrcCD")
	aplngSvrKigyoCd = Session("wk_ComCD")
	apstrSvrUserId = Session("LogonId")

	'FC区分:ｽｰﾊﾟｰﾊﾞｲｻﾞｰ(3)
	apintFcKubun = 3

	apintLength  = 12
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の店舗ﾃﾞｰﾀ取得
	if (afGetTenpo=false) then
		call asErrorHTML
		exit sub
	end if
		
	if (afGetTikuGyo=false) then
		call asErrorHTML
		exit sub
	end if
	
'2009/05/07:ADD-start by katahira
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if

	xStr = "select 売上金額税抜計算区分 " 
	xStr = xStr & "from M_企業修正 " 
	xStr = xStr & "where M_企業修正.企業CD = " & aplngSvrKigyoCd
	
	objRS.Open xStr,objConn
	
	if err<>0 then
	'Dbエラー時処理
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "asMain(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gar163")
		call cfCloseDatabase	
		exit sub
	end if

	if objRS.EOF then
	'データ無し処理
		call asErrorHTML(1)
		call cfCloseDatabase	
		exit sub
	else
		apstrZeinuki = objRS("売上金額税抜計算区分")			'税抜き表示判断
		call cfCloseDatabase	
	end if
'2009/05/07:ADD-end by katahira	

	'HTML作成
	call asMakeHTML
	call asMakeMonth
End Sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名      : function afGetHiduke() 
'*  版数        : 001
'*  機能概要    : 決算日取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*          　  : 2010/03/05 Rev 10.3.5 SVR機能対応 by 後藤
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
    Dim xTemp
    Dim xCol
    Dim xintDefDay				'初期日付

'Rev 10.3.5 :DEL-Start SVRの為店舗区分不要
'	'店舗ｺｰﾄﾞが本部か店舗か判断	
'	apstrSql = "SELECT 店舗区分	 FROM M_店舗" & _
'			   " WHERE 店舗CD=" & aplngTenpoCd & " and 企業CD = " & aglngKigyoCd 
 
'	Select Case cfGetSearchData(apstrSql,agintKBN,true)
'	case SQL_NG
'	'ｴﾗｰ
'		agintError = SQL_NG
'		exit function
'	case SQL_DATA_NONE
'	'検索ﾃﾞｰﾀ無し
'		agintError = 2
'		exit function
'	case SQL_SUCCESS
'	end select
'Rev 10.3.5 :DEL-End
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
'Rev 10.3.5 :UPD-Start
'	'決算月・決算日を抽出
''	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
''			   " WHERE 企業CD=" & aglngKigyoCd
'	apstrSql = "Select 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付,店舗売上初期日付" & _
'			   " From M_企業 LEFT JOIN M_企業修正 " & _
'	           " ON M_企業.企業CD=M_企業修正.企業CD " & _
'	           " Where M_企業.企業CD=" & aglngKigyoCd & "" 
	'店舗区分：本部
	agintKBN = 1
	'M_企業データを取得
	apstrSql = ""
	apstrSql = apstrSql & "SELECT M_企業.決算月"
	apstrSql = apstrSql & "     , M_企業.決算日"
	apstrSql = apstrSql & "     , M_企業.年度ﾌﾗｸﾞ"
	apstrSql = apstrSql & "     , M_企業.月度ﾌﾗｸﾞ"
	apstrSql = apstrSql & "     , M_企業修正.売上初期日付"
	apstrSql = apstrSql & "  FROM M_企業"
	apstrSql = apstrSql & "  LEFT JOIN"
	apstrSql = apstrSql & "       M_企業修正"
	apstrSql = apstrSql & "    ON M_企業.企業CD = M_企業修正.企業CD"
	apstrSql = apstrSql & " WHERE M_企業.企業CD = " & aplngSvrKigyoCd
'Rev 10.3.5 :UPD-End

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "asMain(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gar163")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
		
	'決算日を求める
	agstrKessanD = right("00" & apstrData(1,0),2) '決算日
	agstrKessanM = right("00" & apstrData(0,0),2) '決算月
	agintNendoFlg = apstrData(2,0)	'年度ﾌﾗｸﾞ
	agintGetudoFlg = apstrData(3,0)	'月度ﾌﾗｸﾞ
	
	'年度を検索
	'agstrNendo= cfGetNendo(left(agstrSysDate,7),agstrKessanM,agintNendoFlg)

	'月度を検索
	'agstrGetudo=cfChangeNengetudo(agstrSysDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	'月度を検索
'	agstrGetudo=cfChangeNengetudo(agstrSysDate,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)

	'年度を検索
'	agstrNendo= cfGetTaisyoNendo(agstrGetudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
'	call csChangeNendo(left(agstrGetudo,4),right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateN_F,agstrDateN_T)
'	call csChangeGetudo(agstrGetudo,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrDateG_F,agstrDateG_T)

	'月度を検索
	call csGetGetudo(agstrSysDate,agstrKessanD,agintGetudoFlg,agstrGetudo)
	'年度を検索
	agstrNendo = cfGetTaisyoNendo(agstrGetudo,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)

	'初期表示日付を算出
'Rev 10.3.5 :UPD-Start
'	if agintKbn = "1" then
'		xCol = 4
'	else
'		xCol = 5
'	end if
'	
'	if apstrData(xCol,0)="" or isNull(apstrData(xCol,0)) then
'		xTemp = 0
'	else
'		xTemp = apstrData(xCol,0)
'	end if
'	agstrDefDay = Format(DateAdd("d",-1*cint(xTemp),agstrSysDate),"yyyy/mm/dd")
	if apstrData(4,0)="" or isNull(apstrData(4,0)) then
		xintDefDay = 0
	else
		xintDefDay = apstrData(4,0)				  '初期日付
	end if

	'初期表示年月日を算出
	agstrDefDay = Format(DateAdd("d", -1 * CInt(xintDefDay), agstrSysDate), "yyyy/mm/dd")
'Rev 10.3.5 :UPD-End

	'初期表示月度を検索
	call csGetGetudo(agstrDefDay,agstrKessanD,agintGetudoFlg,agstrDefMonth)
	'初期表示年度を検索
	agstrDefYear = cfGetTaisyoNendo(agstrDefMonth,agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)

	afGetHiduke = true

End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名      : function afGetTenpo() 
'*  版数        : 001
'*  機能概要    : 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/09/27 Ver 001 版数を001とする  by 中本
'*  更新履歴    : 2009/05/07 Ver 9.5.7 閉店店舗対応 by 片平
'*          　  : 2010/03/05 Rev 10.3.5 SVR機能対応 by 後藤
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ
Dim xTo

	afGetTenpo = false
	
	'apstrKitenbi = format(now(),"yyyy/mm/dd")
	'閉店の基点日
	call csGetGetudoDate(agstrDefMonth,agstrKessanD,agintGetudoFlg,apstrKitenbi,xTo)
	
'Rev 10.3.5 :UPD-Start
'	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
'	'店舗区分が「店舗」のみ
''2009/05/07:UPD-start by katahira
''	apstrSql = " SELECT RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4),店舗名称,業態CD" & _
''			   " FROM M_店舗" & _
''			   " WHERE 企業CD=" & aglngKigyoCd & _
''			   " AND 店舗区分=0"
'
'				'閉店対応
'	apstrSql = " SELECT RIGHT('0000000' + CONVERT(VARCHAR,M_店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_店舗.店舗CD),4),店舗名称,業態CD" & _
'			   " FROM M_店舗" & _			
'				" LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD" & _
'				" LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD" & _
'				" WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "  & _
'				" THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "  & _
'				" ELSE '9999/99/99' END)>='" & apstrKitenbi & "'"  & _
'			    " AND M_店舗.企業CD=" & aglngKigyoCd & _
'			    " AND 店舗区分=0"					
''2009/05/07:UPD-end by katahira			   
'			   
'	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
'	if agintKBN = "0" then
'		apstrSql = apstrSql & _
'				   " AND M_店舗.店舗CD=" & aplngTenpoCd
'	end if
'
'	apstrSql = apstrSql & _
'		   " ORDER BY M_店舗.店舗CD" 
'	
'	select case cfMkArraySearchData(apstrSql,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
'	case SQL_NG
'	'ｴﾗｰ
'		agintError = SQL_NG
'		exit function
'	case SQL_DATA_NONE
'	'検索ﾃﾞｰﾀ無し
'		agintError = 2
'		exit function
'	case SQL_SUCCESS
'	end select
	'店舗配列取得
	Select Case cfGetTenpoSVR(aplngSvrKigyoCd, apstrSvrUserId, apstrKitenbi, 0, agstrTenpoDataCnt, agstrTenpoDataTbl, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description, "Error","gar163")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = 3
			Exit Function
	End Select
'Rev 10.3.5 :UPD-End
			   
	
	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	agstrTenpoData = ""
'Rev 10.3.5 :UPD-Start
'	for aplngIndex = 0 to ubound(agstrTenpoDataTbl,2)
	for aplngIndex = 0 to agstrTenpoDataCnt-1
		If agstrTenpoData <> "" Then
			agstrTenpoData = agstrTenpoData + ","
		End If
'Rev 10.3.5 :UPD-End
		agstrTenpoData = agstrTenpoData & right("0000" & agstrTenpoDataTbl(0,aplngIndex),4)
	next

	afGetTenpo = true

End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名      : Sub asMakeHTML() 
'*  版数        : 001
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/09/27 Ver 001 版数を001とする  by 中本
'*              : 2006/05/22 Ver 6.5.26 メニューグループ単位のABC分析 by T.Yoshimura
'*            　: 2009/05/07 Ver 9.5.7 税抜原価率計算対応 by 片平
'*          　  : 2009/06/08 Rev 9.6.8 店舗検索ウィンドウの追加 by 北原
'************************************************************************
%>
	<!--HTML本文開始-->
<%	if agintKBN = "1" then	%>
		<body onload="afInnerHTML(3);sfList(0);" onunload="asWindowChk();afjWinClose();">
<%	else%>
		<body onload="afInnerHTML(3);" onunload="asWindowChk();afjWinClose();">
<%	end if%>	
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<table align="center" width=100% height=100%><tr align="center"><td align="center">
	<!--検索条件ヘッダ-->
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----MODIFY  [WIDTH="590px"] => [WIDTH="% = WIDTH_TABLE_FRMKENSAKU %"] %>
	<table ALIGN="center" WIDTH="<% = WIDTH_TABLE_FRMKENSAKU %>" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	
	<tr>
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----INSERT  [WIDTH="% = WIDTH_TD_CELL1 %"] %>
		<td WIDTH="<% = WIDTH_TD_CELL1 %>" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">出力順</font>
		</td>
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----INSERT  [WIDTH="% = WIDTH_TD_CELL2 %"] %>
		<td WIDTH="<% = WIDTH_TD_CELL2 %>" bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="radio" value="1" name="rdoSort" checked>金額順
			<input type="radio" value="2" name="rdoSort">数量順
			<input type="radio" value="3" name="rdoSort">粗利順
		</td>
		
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----MODIFY  [WIDTH="65px"] => [WIDTH='% = WIDTH_TD_CELL3 %'] %>
		<td WIDTH="<% = WIDTH_TD_CELL3 %>" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">ランク選択</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>">
			<select size="1" name="selRankList" style="WIDTH:70px">
				<option value="NOSELECT" selected>選択なし</option>
				<option value="A">A</option>
				<option value="B">B</option>
				<option value="C">C</option>
			</select>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" align="right">
<% '2006/06/06 Ver 6.5.26 by T.Yoshimura----BEGIN %>
<%	if agintKBN = "1" then	%>
			<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" 
				onclick="reset();afInnerHTML(3);sfList(0);asWindowChk();">
<%	else%>
<% '2006/06/06 Ver 6.5.26 by T.Yoshimura----END %>
			<input type="button" value="入力リセット" style="WIDTH: 100px" id="reset1" name="btnReset" 
				onclick="reset();afInnerHTML(3);asWindowChk();">
<% '2006/06/06 Ver 6.5.26 by T.Yoshimura----BEGIN %>
<%	end if%>	
<% '2006/06/06 Ver 6.5.26 by T.Yoshimura----END %>
		</td>
	</tr>
	<tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">検索条件</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>" >
			<input type="radio" value="1" name="rdoJyoken" 
				onclick="afInnerHTML(1);" >年度
			<input type="radio" value="2" name="rdoJyoken"
				onclick="afInnerHTML(2);">月度
			<input type="radio" value="3" name="rdoJyoken"
				onclick="afInnerHTML(3);" checked>日
		</td>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2">
			<font color="white">対象期間</font>
		</td>
	
		<td  HEIGHT="20px" width="250px" bgcolor="<% = SELL_TABLE_FIELD %>" rowspan="2" colspan="2" id="idTaisyo"></td>

	</tr>
	 <tr>
		<td WIDTH="60px" bgcolor="<% = SELL_TABLE_TITLE %>" >
			<font color="white">出力ﾊﾟﾀｰﾝ</font>
		</td>
		<td bgcolor="<% = SELL_TABLE_FIELD %>">
			<input type="radio" value="1" name="rdoPrevTani" checked>メニュー別
			<input type="radio" value="2" name="rdoPrevTani">部門別
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----BEGIN %>
			<input type="radio" value="3" name="rdoPrevTani">グループ別
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----END %>
		</td>
	</tr>
	</table>
	
	<%
	if agintKBN = "1" then
	%>
		<div id="divSentaku"></div>
	<%
	else
	%>			
		<!--とりあえず１を渡しておく-->
		<input type="hidden" name="rdoTenpoTani" value="3">
		<input type="hidden" name="rdoList" value="0">
		<input type="hidden" name="selMeisaiList" value="<% = Right("0000000" & aplngSvrKigyoCd,8) & Right("000" & aplngTenpoCd,4) %>">
	<%
	end if
	%>

<%
	'2009/05/07:ADD-start by katahira
	if apstrZeinuki = "1" then
%>
	
	<table ALIGN="center" WIDTH="<% = WIDTH_TABLE_FRMKENSAKU %>" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">	
		<tr>
			<td WIDTH="90px" bgcolor="<% = SELL_TABLE_TITLE %>" >
				<font color="white">売上金額</font>
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="checkbox" name="chkZeinukiKbn" onclick="if(chkZeinukiKbn.checked==true){chkZeinukiKbn.value = 1;}">税抜き計算&nbsp&nbsp&nbsp&nbsp※【売上金額】税込⇒税抜への変換
			</td>
		</tr>
	</table>	
<%	
	end if
	'2009/05/07:ADD-end by katahira	
%>	
	</td></tr></table>
		<input type="hidden" name="hidKessanD" value="<% = agstrKessanD %>">
		<input type="hidden" name="hidKessanM" value="<% = agstrKessanM %>">
		<input type="hidden" name="hidTenpoCnt" value="<% = agstrTenpoDataCnt %>">
		<input type="hidden" name="hidTenpoData" value="<% = agstrTenpoData %>">
		<input type="hidden" name="hidNendoFlg" value="<% = agintNendoFlg %>">
		<input type="hidden" name="hidGetudoFlg" value="<% = agintGetudoFlg %>">
		<input type="hidden" name="hidSysYear" value="<% = DatePart("yyyy",now) %>">
		<input type="hidden" name="hidSysMonth" value="<% = DatePart("m",now) %>">
		<input type="hidden" name="hidSysDay" value="<% = DatePart("d",now) %>">
		<input type="hidden" name="hidGatudo" value="<% = right(agstrGetudo,2) %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = agintKBN %>">
		<input type="hidden" name="hidSentakuKbn" value="1">
		<input type="hidden" name="hidPrevFlg">
		<input type="hidden" name="hidFCKbn" value="0">
		<input type="hidden" name="selKigyoList" value="<% = aplngSvrKigyoCd %>">
	</form>
	</body>
	</html>
<%
	call csOpenTenpoSubWinS_multiChk
End Sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名      : Sub asErrorHTML() 
'*  版数        : 001
'*  機能概要    : ｴﾗｰHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/09/27 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gar160/error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
<%
function afGetTikuGyo
'************************************************************************
'*  関数名      : function afGetTikuGyo() 
'*  版数        : 001
'*  機能概要    : 
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2010/03/05 Rev 10.3.5 SVR機能対応 by 後藤
'************************************************************************
Dim apstrSQL
Dim apstrResult
Dim apintFirst
Dim apintReFirst
Dim apintindex

	afGetTikuGyo = false
	
	for apintindex = 0 to 1
	
		select case apintindex
		case 0
'Rev 10.3.5 :UPD-Start
'			apstrSQL = "select RIGHT('0000000' + CONVERT(VARCHAR,M_地区.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_地区.地区CD),4),地区名称 from M_地区 where 企業CD = " & aglngKigyoCd & " order by 地区CD"
			apstrSQL = "SELECT RIGHT('0000000' + CONVERT(VARCHAR,M_地区.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_地区.地区CD),4) AS 企業地区CD,地区名称"
			apstrSQL = apstrSQL & " FROM M_地区 INNER JOIN M_店舗 ON M_地区.企業CD = M_店舗.企業CD AND M_地区.地区CD = M_店舗.地区CD"
			apstrSQL = apstrSQL & " INNER JOIN (SELECT 企業CD,店舗CD FROM M_SVR担当店舗 "
			apstrSQL = apstrSQL & "              WHERE ﾛｸﾞｲﾝ企業CD = " & aplngSvrKigyoCd
			apstrSQL = apstrSQL & "                AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & apstrSvrUserId & "') AS M_SVR担当店舗"
			apstrSQL = apstrSQL & " ON M_SVR担当店舗.企業CD = M_店舗.企業CD AND M_SVR担当店舗.店舗CD = M_店舗.店舗CD"
			apstrSQL = apstrSQL & " GROUP BY M_地区.地区CD, M_地区.地区名称,M_地区.企業CD"
			apstrSQL = apstrSQL & " ORDER BY 企業地区CD"
'Rev 10.3.5 :UPD-End
			apstrResult = cfMkArraySearchData(apstrSQL,apintFirst,agstrFirst,true)
		case 1
'Rev 10.3.5 :UPD-Start
'			apstrSQL = "select RIGHT('0000000' + CONVERT(VARCHAR,M_業態.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_業態.業態CD),4),業態名称 from M_業態 where 企業CD = " & aglngKigyoCd & " order by 業態CD"
			apstrSQL = "SELECT RIGHT('0000000' + CONVERT(VARCHAR,M_業態.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M_業態.業態CD),4) as 企業業態CD,業態名称"
			apstrSQL = apstrSQL & " FROM M_業態 INNER JOIN M_店舗 ON M_業態.企業CD = M_店舗.企業CD AND M_業態.業態CD = M_店舗.業態CD"
			apstrSQL = apstrSQL & " INNER JOIN (SELECT 企業CD,店舗CD FROM M_SVR担当店舗 "
			apstrSQL = apstrSQL & "              WHERE ﾛｸﾞｲﾝ企業CD = " & aplngSvrKigyoCd
			apstrSQL = apstrSQL & "                AND ﾛｸﾞｲﾝﾕｰｻﾞID = '" & apstrSvrUserId & "') AS M_SVR担当店舗"
			apstrSQL = apstrSQL & " ON M_SVR担当店舗.企業CD = M_店舗.企業CD AND M_SVR担当店舗.店舗CD = M_店舗.店舗CD"
			apstrSQL = apstrSQL & " GROUP BY M_業態.業態CD, M_業態.業態名称,M_業態.企業CD"
			apstrSQL = apstrSQL & " ORDER BY 企業業態CD"
'Rev 10.3.5 :UPD-End
			apstrResult = cfMkArraySearchData(apstrSQL,apintReFirst,agstrReFirst,true)
		end select
			
		select case apstrResult
		case SQL_NG
		'エラー
			agintError = SQL_NG
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			select case apintindex
			case 0
				agintError = 4
				exit function
			case 1
				agintError = 5
				exit function
			end select
		end select
	next
	
	afGetTikuGyo = true
	
end function
%>
<%
Sub asMakeMonth()
'************************************************************************
'*  関数名      : Sub asMakeMonth() 
'*  版数        : 001
'*  機能概要    : 日付HTML作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/09/27 Ver 001 版数を001とする  by 中本
'*              : 2006/03/24 Ver 002 店舗名セレクトボックス幅拡張  by toho大森
'*              : 2006/05/22 Ver 6.5.26 メニューグループ単位のABC分析 by T.Yoshimura
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
var agstrSysDate = "" + <%=left(agstrSysDate,4)%> + <%=mid(agstrSysDate,6,2)%> + <%=right(agstrSysDate,2)%>;
var xHTML;
function afInnerHTML(apFlg)
{
//apFlg=1･･･年
//apFlg=2･･･月
//apFlg=3･･･日
var apstrHTML;
var apOnclick;
	//対象日FROM
	if (apFlg==3) {
		apOnclick="onclick='afGetYoubiFrom();afGetYoubiTo();'";
	}
	apstrHTML = "<select size='1' name='TaisyoFrom_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";
	if (apFlg==1){
		<% for apintIdx = cint(agstrNendo) - URIAGE_YEARRANGE to cint(agstrNendo) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年度";
	}else{
		if (apFlg==2){
		<%	for apintIdx = cint(left(agstrGetudo,4)) - URIAGE_YEARRANGE to cint(left(agstrGetudo,4)) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
		apstrHTML = apstrHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
		<%	for apintIdx = 1 to 12 %>
			apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next %>			
			apstrHTML = apstrHTML + "</select>&nbsp;月度";
		}else{
			<%	for apintIdx = cint(left(agstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(agstrSysDate,4)) %>
				apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
			<%	next %>	
		
			apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
			apstrHTML = apstrHTML + "<select name='TaisyoFrom_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 12 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
				apstrHTML = apstrHTML + "<select name='TaisyoFrom_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 31 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiFrom'></font>";
		}
	}

	apstrHTML = apstrHTML + "&nbsp;～　<br>";
	
	//対象日TO
	apstrHTML = apstrHTML + "<select size='1' name='TaisyoTo_Year' style='HEIGHT: 20px; WIDTH: 55px' " + apOnclick + ">";

	if (apFlg==1){
		<%	for apintIdx = cint(agstrNendo) - URIAGE_YEARRANGE to cint(agstrNendo) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年度";
	}else{
		if (apFlg==2){
		<%	for apintIdx = cint(left(agstrGetudo,4)) - URIAGE_YEARRANGE to cint(left(agstrGetudo,4)) %>
			apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
		<%	next %>	
		apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";

		apstrHTML = apstrHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
		<%	for apintIdx = 1 to 12 %>
			apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
		<%	next %>
			apstrHTML = apstrHTML + "</select>&nbsp;月度";
		}else{
			<%	for apintIdx = cint(left(agstrSysDate,4)) - URIAGE_YEARRANGE to cint(left(agstrSysDate,4)) %>
				apstrHTML = apstrHTML + "<option value='<% = apintIdx %>'><%=apintIdx%></option>";
			<%	next %>	
			apstrHTML = apstrHTML + "</select>&nbsp;年&nbsp;";
			apstrHTML = apstrHTML + "<select name='TaisyoTo_Month' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 12 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;月&nbsp;";
				apstrHTML = apstrHTML + "<select name='TaisyoTo_Day' size='1' style='HEIGHT: 20px; WIDTH: 40px' " + apOnclick + ">";
			<%	for apintIdx = 1 to 31 %>
				apstrHTML = apstrHTML + "<option value='<% = right("00" & apintIdx,2) %>'><%=apintIdx%></option>";
			<%	next %>
				apstrHTML = apstrHTML + "</select>&nbsp;日&nbsp;<font id='YoubiTo'></font>";
		}
	}

	idTaisyo.innerHTML=apstrHTML;
	if (apFlg==1){
		frmKensaku.TaisyoFrom_Year.value=<% = left(agstrDefYear,4) %>;
		frmKensaku.TaisyoTo_Year.value=<% = left(agstrDefYear,4) %>;
	}else{
		if (apFlg==2){
			frmKensaku.TaisyoFrom_Year.value="<% = left(agstrDefMonth,4) %>";
			frmKensaku.TaisyoFrom_Month.value="<% = right(agstrDefMonth,2) %>";
			frmKensaku.TaisyoTo_Year.value="<% = left(agstrDefMonth,4) %>";
			frmKensaku.TaisyoTo_Month.value="<% = right(agstrDefMonth,2) %>";
		}else{
			frmKensaku.TaisyoFrom_Year.value=<% = left(agstrDefDay,4) %>;
			frmKensaku.TaisyoFrom_Month.value="<% = mid(agstrDefDay,6,2) %>";
			frmKensaku.TaisyoFrom_Day.value="<% = right(agstrDefDay,2) %>";
			frmKensaku.TaisyoTo_Year.value=<% = left(agstrDefDay,4) %>;
			frmKensaku.TaisyoTo_Month.value="<% = mid(agstrDefDay,6,2) %>";
			frmKensaku.TaisyoTo_Day.value="<% = right(agstrDefDay,2) %>";
			afGetYoubiFrom();
			afGetYoubiTo();
		}
	}
}


//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmKensaku.TaisyoFrom_Year", _
					"document.frmKensaku.TaisyoFrom_Month", _
					"document.frmKensaku.TaisyoFrom_Day","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmKensaku.TaisyoTo_Year", _
					"document.frmKensaku.TaisyoTo_Month", _
					"document.frmKensaku.TaisyoTo_Day","YoubiTo" %>
	return true;
}

//対象期間チェック
function afTaisyobiChk()
{
	var apstrChkDate;
	var apstrYF;
	var apstrYT;
	var apstrDay;
	
	
	if (document.frmKensaku.rdoJyoken[0].checked==true){
	//年
		
		//対象年(From,To)大小比較チェック
		if (frmKensaku.TaisyoFrom_Year.value > frmKensaku.TaisyoTo_Year.value){
			alert("年の範囲指定が誤っています");
			return false;
		}
		
//2003/02/26 DEL_S		
//		apstrChkDate = <%=agstrNendo%>;
//	
//		//システム日付以降はエラー
//		if (eval(apstrChkDate) < eval(frmKensaku.TaisyoTo_Year.value)) {
//			alert("今年度以降は入力できません");
//			return false;
//		}
//2003/02/26 DEL_E
	
	//月	
	}else if (document.frmKensaku.rdoJyoken[1].checked==true){

		if (frmKensaku.TaisyoFrom_Year.value + "/" + frmKensaku.TaisyoFrom_Month.value > frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
			alert("月の範囲指定が誤っています");
			return false;
		}
		
		apstrChkDate = frmKensaku.hidSysYear.value + "/" + frmKensaku.hidGatudo.value;

		//システム日付以降はエラー
		if (apstrChkDate < frmKensaku.TaisyoTo_Year.value + "/" + frmKensaku.TaisyoTo_Month.value) {
			alert("今月度以降は入力できません");
			return false;
		}

		
	//日	
	}else{

		//対象年月日(From,To)妥当チェック
		<% csChkDate "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day" %>
		<% csChkDate "frmKensaku.TaisyoTo_Year", "frmKensaku.TaisyoTo_Month", "frmKensaku.TaisyoTo_Day" %>
				     
		//対象年月日(From,To)大小比較チェック
		<% csDatecompare "frmKensaku.TaisyoFrom_Year", "frmKensaku.TaisyoFrom_Month", "frmKensaku.TaisyoFrom_Day", _
						 "frmKensaku.TaisyoTo_Year","frmKensaku.TaisyoTo_Month","frmKensaku.TaisyoTo_Day" %>
		
		
		//システム日付以降はエラー
		if (afSysDateCompare(document.frmKensaku.TaisyoTo_Year,document.frmKensaku.TaisyoTo_Month,document.frmKensaku.TaisyoTo_Day)==false){return false};

	}
		return true;

}

//システム日付大小比較チェック
function afSysDateCompare(xYear,xMonth,xDay)
{
	var xSysYear = document.frmKensaku.hidSysYear.value;
	var xSysMonth = document.frmKensaku.hidSysMonth.value;
	var xSysDay = document.frmKensaku.hidSysDay.value;
	var xSysDate;
	var xTaisyoTo;
	
	//システム月のフォーマット
	xSysDate = xSysYear;
	if (xSysMonth.length == 1){
		xSysDate = xSysDate + "0" + xSysMonth;
	}else{
		xSysDate = xSysDate + xSysMonth;
	}
	
	//システム日のフォーマット
	if (xSysDay.length == 1){
		xSysDate = xSysDate + "0" + xSysDay;
	}else{
		xSysDate = xSysDate + xSysDay;
	}
	
	//対象月TOのフォーマット
	xTaisyoTo = xYear.value;
	if (xMonth.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xMonth.value;
	}else{
		xTaisyoTo = xTaisyoTo + xMonth.value;
	}
	
	//対象日TOのフォーマット
	if (xDay.value.length == 1){
		xTaisyoTo = xTaisyoTo + "0" + xDay.value;
	}else{
		xTaisyoTo = xTaisyoTo + xDay.value;
	}

	//大小比較
	if (eval(xTaisyoTo) > eval(xSysDate)){
		alert("今日の日付以降は入力できません");
		return false;
	}
	return true;
}
	<%
	if agintKBN = "1" then
	%>
	function sfList(xFlg){

	afjWinClose();
	
	var xChohyo;
	switch(xFlg){
	
	//地区選択時
	case 0:		
	
		if(frmKensaku.hidSentakuKbn.value==2 || frmKensaku.hidSentakuKbn.value==5 || frmKensaku.hidSentakuKbn.value==6){
			if (frmKensaku.rdoList[0].checked == true){
				xChohyo = 1;
			}else{	
				xChohyo = 2;
			}			
		}else{
			xChohyo = 1;
		}

<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----MODIFY  [WIDTH='590px'] => [WIDTH='% = WIDTH_TABLE_FRMKENSAKU %'] %>
		xHTML = "<table ALIGN='center' WIDTH='<% = WIDTH_TABLE_FRMKENSAKU %>' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = BUYING_TABLE_BORDERCOLOR %>' bordercolordark='<% = SELL_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = SELL_TABLE_BORDERCOLORLIGHT %>'>"
		xHTML = xHTML + "<tr>"
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----MODIFY  [WIDTH='60px'] => [WIDTH='% = WIDTH_TD_CELL1 %'] %>
		xHTML = xHTML + "<td WIDTH='<% = WIDTH_TD_CELL1 %>' bgcolor='<% = SELL_TABLE_TITLE %>' rowspan='2'>"
		xHTML = xHTML + "<font color='white'>出力区分</font>"
		xHTML = xHTML + "</td>"
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----INSERT  [WIDTH='% = WIDTH_TD_CELL2 %'] %>
		xHTML = xHTML + "<td WIDTH='<% = WIDTH_TD_CELL2 %>' bgcolor='<% = SELL_TABLE_FIELD %>' rowspan='2'>"
		xHTML = xHTML + "<input type='radio' value='1' name='rdoTenpoTani' onclick='sfList(0)' checked>地区別 "
		xHTML = xHTML + "<input type='radio' value='2' name='rdoTenpoTani' onclick='sfList(1)'>業態別<br>"
		xHTML = xHTML + "<input type='radio' value='3' name='rdoTenpoTani' onclick='sfList(2)'>店舗別"
//		xHTML = xHTML + "<input type='radio' value='4' name='rdoTenpoTani' onclick='sfList(3)'>総合計"
		xHTML = xHTML + "</td>"
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----INSERT  [WIDTH='% = WIDTH_TD_CELL3 %'] %>
		xHTML = xHTML + "<td WIDTH='<% = WIDTH_TD_CELL3 %>' HEIGHT='28px' bgcolor='<% = SELL_TABLE_TITLE %>'>"
		xHTML = xHTML + "<font color='white'><label id='labOya'>地区名称</label></font>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "<td bgcolor='<% = SELL_TABLE_FIELD %>' colspan='2'>"
		xHTML = xHTML + "<div id='Oya'></div>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "</tr>"
		xHTML = xHTML + "<tr>"
		xHTML = xHTML + "<td HEIGHT='27px' WIDTH='65px' bgcolor='<% = SELL_TABLE_TITLE %>'>"
		xHTML = xHTML + "<font color='white'>帳票選択</font>"
		xHTML = xHTML + "</td>"
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----DELETE  [WIDTH='247px'] %>
		xHTML = xHTML + "<td bgcolor='<% = SELL_TABLE_FIELD %>'  colspan='2' nowrap>"
		if (xChohyo==1){
			xHTML = xHTML + "<input type='radio' value='0' name='rdoList' checked>店舗明細"
			xHTML = xHTML + "<input type='radio' value='1' name='rdoList'>合計のみ"
		}else{
			xHTML = xHTML + "<input type='radio' value='0' name='rdoList'>店舗明細"
			xHTML = xHTML + "<input type='radio' value='1' name='rdoList' checked>合計のみ"
		}
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "</tr>"
		xHTML = xHTML + "</table>"
	
		divSentaku.innerHTML=xHTML;
		
		xHTML = "<select name='selMeisaiList' style='width:100%'>"
		xHTML = xHTML + "<option value='NOSELECT'>選択なし</option>"
		<%for apintIdx = 0 to ubound(agstrFirst,2)%>
			xHTML = xHTML + "<option value='<%=agstrFirst(0,apintIdx)%>'><%=agstrFirst(1,apintIdx)%></option>"
		<%next%>
		xHTML = xHTML + "</select>"
		Oya.innerHTML=xHTML;
		labOya.innerHTML="地区名称"

		frmKensaku.hidSentakuKbn.value=xFlg+1;
		return true;
	//業態選択時
	case 1:
	
		if(frmKensaku.hidSentakuKbn.value==1 || frmKensaku.hidSentakuKbn.value==5 || frmKensaku.hidSentakuKbn.value==6){
			if (frmKensaku.rdoList[0].checked == true){
				xChohyo = 1;
			}else{	
				xChohyo = 2;
			}			
		}else{
			xChohyo = 1;
		}

<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----MODIFY  [WIDTH='590px'] => [WIDTH='% = WIDTH_TABLE_FRMKENSAKU %'] %>
		xHTML = "<table ALIGN='center' WIDTH='<% = WIDTH_TABLE_FRMKENSAKU %>' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = BUYING_TABLE_BORDERCOLOR %>' bordercolordark='<% = SELL_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = SELL_TABLE_BORDERCOLORLIGHT %>'>"
		xHTML = xHTML + "<tr>"
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----MODIFY  [WIDTH='60px'] => [WIDTH='% = WIDTH_TD_CELL1 %'] %>
		xHTML = xHTML + "<td WIDTH='<% = WIDTH_TD_CELL1 %>' bgcolor='<% = SELL_TABLE_TITLE %>' rowspan='2'>"
		xHTML = xHTML + "<font color='white'>出力区分</font>"
		xHTML = xHTML + "</td>"
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----INSERT  [WIDTH='% = WIDTH_TD_CELL2 %'] %>
		xHTML = xHTML + "<td WIDTH='<% = WIDTH_TD_CELL2 %>' bgcolor='<% = SELL_TABLE_FIELD %>' rowspan='2'>"
		xHTML = xHTML + "<input type='radio' value='1' name='rdoTenpoTani' onclick='sfList(0)'>地区別 "
		xHTML = xHTML + "<input type='radio' value='2' name='rdoTenpoTani' onclick='sfList(1)' checked>業態別<br>"
		xHTML = xHTML + "<input type='radio' value='3' name='rdoTenpoTani' onclick='sfList(2)'>店舗別"
//		xHTML = xHTML + "<input type='radio' value='4' name='rdoTenpoTani' onclick='sfList(3)'>総合計"
		xHTML = xHTML + "</td>"
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----INSERT  [WIDTH='% = WIDTH_TD_CELL3 %'] %>
		xHTML = xHTML + "<td WIDTH='<% = WIDTH_TD_CELL3 %>' HEIGHT='28px' bgcolor='<% = SELL_TABLE_TITLE %>'>"
		xHTML = xHTML + "<font color='white'><label id='labOya'>地区名称</label></font>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "<td bgcolor='<% = SELL_TABLE_FIELD %>' colspan='2'>"
		xHTML = xHTML + "<div id='Oya'></div>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "</tr>"
		xHTML = xHTML + "<tr>"
		xHTML = xHTML + "<td HEIGHT='27px' WIDTH='65px' bgcolor='<% = SELL_TABLE_TITLE %>'>"
		xHTML = xHTML + "<font color='white'>帳票選択</font>"
		xHTML = xHTML + "</td>"
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----DELETE  [WIDTH='247px'] %>
		xHTML = xHTML + "<td bgcolor='<% = SELL_TABLE_FIELD %>'  colspan='2' nowrap>"
		if (xChohyo==1){
			xHTML = xHTML + "<input type='radio' value='0' name='rdoList' checked>店舗明細"
			xHTML = xHTML + "<input type='radio' value='1' name='rdoList'>合計のみ"
		}else{
			xHTML = xHTML + "<input type='radio' value='0' name='rdoList'>店舗明細"
			xHTML = xHTML + "<input type='radio' value='1' name='rdoList' checked>合計のみ"
		}
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "</tr>"
		xHTML = xHTML + "</table>"
	
		divSentaku.innerHTML=xHTML;	

		xHTML = "<select name='selMeisaiList' style='width:100%'>"
		xHTML = xHTML + "<option value='NOSELECT'>選択なし</option>"
		<%for apintIdx = 0 to ubound(agstrReFirst,2)%>
			xHTML = xHTML + "<option value='<%=agstrReFirst(0,apintIdx)%>'><%=agstrReFirst(1,apintIdx)%></option>"
		<%next%>
		xHTML = xHTML + "</select>"
		Oya.innerHTML=xHTML;
		labOya.innerHTML="業態名称"

		frmKensaku.hidSentakuKbn.value=xFlg+1;
		return true;
	//店舗選択時
	case 2:
	
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----MODIFY  [WIDTH='590px'] => [WIDTH='% = WIDTH_TABLE_FRMKENSAKU %'] %>
		xHTML = "<table ALIGN='center' WIDTH='<% = WIDTH_TABLE_FRMKENSAKU %>' BORDER='1' CELLSPACING='1' CELLPADDING='2' bordercolor='<% = BUYING_TABLE_BORDERCOLOR %>' bordercolordark='<% = SELL_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = SELL_TABLE_BORDERCOLORLIGHT %>'>"
		xHTML = xHTML + "<tr>"
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----MODIFY  [WIDTH='60px'] => [WIDTH='% = WIDTH_TD_CELL1 %'] %>
		xHTML = xHTML + "<td WIDTH='<% = WIDTH_TD_CELL1 %>' bgcolor='<% = SELL_TABLE_TITLE %>' rowspan='2'>"
		xHTML = xHTML + "<font color='white'>出力区分</font>"
		xHTML = xHTML + "</td>"
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----INSERT  [WIDTH='% = WIDTH_TD_CELL2 %'] %>
		xHTML = xHTML + "<td WIDTH='<% = WIDTH_TD_CELL2 %>' bgcolor='<% = SELL_TABLE_FIELD %>' rowspan='2'>"
		xHTML = xHTML + "<input type='radio' value='1' name='rdoTenpoTani' onclick='sfList(0)'>地区別 "
		xHTML = xHTML + "<input type='radio' value='2' name='rdoTenpoTani' onclick='sfList(1)'>業態別<br>"
		xHTML = xHTML + "<input type='radio' value='3' name='rdoTenpoTani' onclick='sfList(2)' checked>店舗別"
//		xHTML = xHTML + "<input type='radio' value='4' name='rdoTenpoTani' onclick='sfList(3)'>総合計"
		xHTML = xHTML + "</td>"
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----MODIFY  [WIDTH='65px'] => [WIDTH='% = WIDTH_TD_CELL3 %'] %>
		xHTML = xHTML + "<td WIDTH='<% = WIDTH_TD_CELL3 %>' bgcolor='<% = SELL_TABLE_TITLE %>' rowspan='2'>"
		xHTML = xHTML + "<font color='white'>店舗名</font>"
		xHTML = xHTML + "</td>"
//		xHTML = xHTML + "<td bgcolor='<% = SELL_TABLE_FIELD %>' rowspan='2' colspan='2'>"
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----DELETE  [WIDTH='247px'] %>
		xHTML = xHTML + "<td bgcolor='<% = SELL_TABLE_FIELD %>' rowspan='2' colspan='1'>"
		xHTML = xHTML + "<table BORDER='0' CELLSPACING='0' CELLPADDING='1'>"
		xHTML = xHTML + "<tr>"
		xHTML = xHTML + "<td>"
//		xHTML = xHTML + "<select name='selMeisaiList' style='WIDTH: 155px' multiple size='3'>"
		xHTML = xHTML + "<select name='selMeisaiList' style='WIDTH: 210px' multiple size='3'>"
		xHTML = xHTML + "<option selected value='NOSELECT'>選択なし</option>"
		<%	for apintIdx=0 to agstrTenpoDataCnt-1%>
		xHTML = xHTML + "<option value='<% = agstrTenpoDataTbl(0,apintIdx)%>'><% = agstrTenpoDataTbl(1,apintIdx) %></option>"
		<%	next%>
		xHTML = xHTML + "</select>"
		xHTML = xHTML + "</td>"
//20090609 add start by kita		
		xHTML = xHTML + "<td>"
		xHTML = xHTML + "<input align='center' type='button' width='100px' name='btnTenpo' value='店舗検索' onclick=\"afjWinClose();csOpenTenpoSubWinS_multiChk('frmKensaku.selMeisaiList',<%=aplngSvrKigyoCd%>,'<%=apstrKitenbi%>',0,<%=apintFcKubun%>,'',undefined,<%=apintLength%>);\">"
		xHTML = xHTML + "</td>"
//20090609 add end by kita
		xHTML = xHTML + "</tr>"
		xHTML = xHTML + "</table>"
		xHTML = xHTML + "</td>"
		xHTML = xHTML + "</tr>"	
		xHTML = xHTML + "</table>"
	
		divSentaku.innerHTML=xHTML;

//		xHTML = "<select name='selCD' style='width:100%' disabled>"
//		xHTML = xHTML + "<option value='NOSELECT'>選択なし</option>"
//		xHTML = xHTML + "</select>"
//		Oya.innerHTML=xHTML;
	
		frmKensaku.hidSentakuKbn.value=xFlg+1;
				
		return true;
	//総合計選択時
	case 3:
		if(frmKensaku.hidSentakuKbn.value==3){
			//店舗選択不可
			frmKensaku.selMeisaiList.value ="NOSELECT";
			frmKensaku.selMeisaiList.disabled = true;
			frmKensaku.btnTenpo.disabled = true;
		}else if(frmKensaku.hidSentakuKbn.value<3){
			xHTML = "<select name='selMeisaiList' style='width:100%' disabled>"
			xHTML = xHTML + "<option value='NOSELECT'>選択なし</option>"
			xHTML = xHTML + "</select>"
			Oya.innerHTML=xHTML;
			//帳票選択を押下不可に
			frmKensaku.rdoList[0].disabled =true;
			frmKensaku.rdoList[1].disabled =true;
		}
		frmKensaku.hidSentakuKbn.value= eval(frmKensaku.hidSentakuKbn.value) + xFlg + 1;
		
		return true;
	}}
	<%
	end if
	%>
//-->
</script>
<%
end sub
%>

