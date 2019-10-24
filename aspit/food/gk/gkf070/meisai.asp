<%@ Language=VBScript %>
<% Option Explicit %>
<% 
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/21 Ver 001 版数を001とする  by 山本
'*                : 2008/03/19 rev 8.3.19 自社仕入先CDでのソート機能追加 by 大庭
'*              　: 2012/01/16 rev 12.01.16 支払伝票自動起票機能追加 by 酒匂
'*              　: 2019/04/08 rev 19.04.08 No.18_015 軽減税率対応(s-57) by 川浪
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
	Dim xSQL            'SQL文
	Dim xGroup	        'GroupBy句 
	Dim aglngIdx		'ループカウンタ
    Dim agstrShiharaibi   '発注日　
    Dim aglngKigyoCd    '企業コード
    Dim agintRcdNum     '表示件数
    Dim agstrTblData()
    Dim agintKensakuHoukou  '検索方向
	Dim aglngDataTotal      '検索データトータル件数
	Dim agintHyoujiKensu
	Dim xResultFlg			'検索結果フラグ
	Dim agstrShiharaibiFrom
	Dim	agstrShiharaibiTo
	Dim agstrShiharaibiM
	Dim agstrErrStr			'エラーメッセージ
	dim agstrDenpyoNo
	Dim apstrSysDate
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">

<script Language="JavaScript">
<!--
	history.forward(); 
	
-->
</script>
</head>

<%
	'メイン
	call Main
	
sub Main()
	'伝票番号
	agstrDenpyoNo = request("hidDenpyouNo")
    '企業コードセット　
    aglngKigyoCd=Session("wk_ComCD")
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'DB接続
	If Not cfConnectDatabase() Then
		Call csOutputLogTxt(err.number, "Main(meisai.asp):DB接続ｴﾗｰ(" & err.Description & ")", "Error", "gkf070")
		Call ErrorHTML("データベースエラー(管理者に問い合わせてください)")
		Call asErrorHTML()
		Exit Sub
	End If
	
	if Request("hidPhase") <> 0 then 
		'自動起票押下時
		if afAutoInsert() = false then exit sub
	
	end if
	
	'明細表示
	call MeisaiHTML
	
	'DB接続解除
	Call cfCloseDatabase

	
End sub
%>

<%
Sub MeisaiHTML()
'************************************************************************
'*  関数名　　: Sub MeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'*            : 2008/03/19 rev 8.3.19 自社仕入先CDでのソート機能追加 by 大庭
'************************************************************************
	
	'伝票番号チェック
	if agstrDenpyoNo <> "" then
		call asTyokudenHTML
		exit sub
	end if

    '検索方向セット
    if request("hidKensakuHoukou") = "" then
		agintKensakuHoukou=0
		'表示件数
		agintHyoujiKensu = request("selHyoujiKensu")
		'支払日セット(初回時)
		agstrShiharaibiM = Request("selShiharaibi_Month")
		'初期検索時Session変数をセット
		if Len(agstrShiharaibiM) = 1 then
			agstrShiharaibiM = "0" & agstrShiharaibiM
		end if 
		agstrShiharaibi = Request("selShiharaibi_Year") & "/" & agstrShiharaibiM
 	
 	else
		'表示件数
		agintHyoujiKensu = request("hidHyoujiKensu")
	    '支払日
	    agstrShiharaibi = request("hidShiharaibi")
	    '検索方向
	    agintKensakuHoukou=request("hidKensakuHoukou")
	end if

 	'支払日検索開始日
 	agstrShiharaibiFrom = agstrShiharaibi & "/01"
 	'支払日検索終了日
 	agstrShiharaibiTo = cfGetLastDate(agstrShiharaibi)

	
    xSQL = " SELECT K_支払伝票HF.支払日, K_支払伝票HF.仕入先CD, M_企業仕入先.仕入先略称,"
    xSQL = xSQL & " K_支払伝票HF.伝票番号, K_支払伝票HF.伝票合計金額,"

	if request("hidSort") = "0" then  
		'仕入先CD優先         
        xSQL = xSQL & "K_支払伝票HF.仕入先CD"
    else
		'自社仕入先CD優先
    	xSQL = xSQL & "case when 自社仕入先CD is null OR 自社仕入先CD = '' "   
		xSQL = xSQL & "  then convert(varchar,K_支払伝票HF.仕入先CD) else 自社仕入先CD end "
    end if        
          
    'From       
    xSQL = xSQL & " FROM K_支払伝票HF"
    xSQL = xSQL & " INNER JOIN M_企業仕入先 ON K_支払伝票HF.企業CD = M_企業仕入先.企業CD AND" 
    xSQL = xSQL & " K_支払伝票HF.仕入先CD = M_企業仕入先.仕入先CD"

	'Where		    	
	if request("hidSelected") <> "" then
		xSQL = xSQL & " Where K_支払伝票HF.支払日 BETWEEN '" & agstrShiharaibiFrom & "'" 
		xSQL = xSQL & " AND '" & agstrShiharaibiTo & "'" 
		xSQL = xSQL & " AND K_支払伝票HF.企業CD = " & aglngKigyoCd 
                   
    else
		xSQL = xSQL & " Where K_支払伝票HF.支払日 BETWEEN '" & agstrShiharaibiFrom & "'" 
		xSQL = xSQL & " AND '" & agstrShiharaibiTo & "'" 
		xSQL = xSQL & " AND K_支払伝票HF.企業CD =" & aglngKigyoCd 
		xSQL = xSQL & " AND K_支払伝票HF.仕入先CD in ( " & request("selShiiresaki") & ")"  
    end if

	'Order by
	if request("hidSort") = "0" then
		'仕入先CD優先
		xSQL = xSQL & " ORDER BY K_支払伝票HF.支払日,K_支払伝票HF.仕入先CD,K_支払伝票HF.伝票番号"		
	else
		'自社仕入先CD優先
		xSQL = xSQL & " ORDER BY K_支払伝票HF.支払日,"

		'自社仕入先CDがあれば、自社仕入先CD優先にてソート
		xSQL = xSQL & " case when M_企業仕入先.自社仕入先CD is null or M_企業仕入先.自社仕入先CD = '' "
		xSQL = xSQL & "   then right('0000000' + convert(varchar,M_企業仕入先.仕入先CD),8) "
		xSQL = xSQL & "   else case when isnumeric(M_企業仕入先.自社仕入先CD)=0"
		xSQL = xSQL & "          then M_企業仕入先.自社仕入先CD "
		xSQL = xSQL & "          else right('0000000' + convert(varchar, M_企業仕入先.自社仕入先CD),8) end"
		xSQL = xSQL & " end,"		
		xSQL = xSQL & " K_支払伝票HF.伝票番号"
	
	end if 

	
    '検索開始レコード位置設定
	agintRcdNum=request("hidRcdNumber")
	
	'検索データの取得
	xResultFlg = cfMkSearchTbl(xSQL,agintKensakuHoukou,cInt(agintHyoujiKensu),agintRcdNum,aglngDataTotal,agstrTblData,false)
    
	select case xResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'検索データ総数設定
		aglngDataTotal = 0
		call NullHTML
		exit sub
	case SQL_NG
	'エラー
		call ErrorHTML("データベースエラー(管理者に問い合わせてください)")
        call csOutputLogTxt(err.number, "MeisaiHTML(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gkf070")
		exit sub
	case else
	'HTML文作成
		'前週実績
		call EditHTML
	end select	
End sub
%>

<%
Sub EditHTML()
'************************************************************************
'*  関数名　　: Sub EditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************

Dim xbtnBack
Dim xbtnNext
Dim xIdx

	select case xResultFlg
	'ボタン表示なし
	case BUTTON_NONE
		xbtnBack = ""
		xbtnNext = ""
	'最後のページ		
	case BUTTON_BACK	
		xbtnBack = "<INPUT type='button' value='前のデータ' name='btnBack' onclick='asjMovePage(" & agintRcdNum & ",2);'>"
		xbtnNext = ""
	'途中のページ		
	case BUTTON_BOTH
		xbtnBack = "<INPUT type='button' value='前のデータ' name='btnBack' onclick='asjMovePage(" & agintRcdNum & ",2);'>"
		xbtnNext = "<INPUT type='button' value='次のデータ' name='btnNext' onclick='asjMovePage(" & agintRcdNum & ",1);'>"
	'最初のページ	
	case BUTTON_NEXT
		xbtnBack = ""
		xbtnNext = "<INPUT type='button' value='次のデータ' name='btnNext' onclick='asjMovePage(" & agintRcdNum & ",1);'>"
	end select 
		
	'HTML作成
	%>
	<BODY onUnload="">
	<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0><TR><TD NOWRAP align=center valign=top>
	
		<table width="500px" ALIGN="center" HEIGHT="26px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<TR>
		<TD NOWRAP align=center width=100px><%=xbtnBack%></TD>
	    <TD>
	    <table WIDTH="300px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = Buying_TABLE_BORDERCOLOR %> 
	    bordercolordark=<% = Buying_TABLE_BORDERCOLORDARK %> bordercolorlight=<% =Buying_TABLE_BORDERCOLORLIGHT %>>
		<TR>
		<TD NOWRAP bgcolor=<% = Buying_TABLE_TITLE %> align=center>
			<FONT color=white>件数：<STRONG><% = aglngDataTotal %></STRONG>
			件（
			</FONT>			
			<select name="selPage" style="WIDTH:45px" onchange="asjMovePage(<%=agintHyoujiKensu%> * (this.value - 2),1);">
			<%for xIdx=1 to (clng(aglngDataTotal)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu)
				if xIdx = clng(agintRcdNum)/clng(agintHyoujiKensu)+1 then
					%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
				else
					%><option value="<%=xIdx%>"><%=xIdx%></option><%
				end if
			next%>
			</select>
			<FONT color=white>
			/<% = (agintHyoujiKensu + aglngDataTotal - 1)\agintHyoujiKensu %>ページ）
			</FONT>
		</TD>
		</TR>
		</TABLE>
		</TD>
		<TD NOWRAP align=center width=100px><%=xbtnNext%></TD>
		</TR>
		</table>
			<%
		'検索結果データ表示
		call KekkaTbl
		%>
		</TD></TR>
		</table></TD></TR></TABLE>
		
		<!--ページ遷移用フォーム-->
		<FORM action="meisai.asp" method="post" name="frmNextPage" target="fraMeisai">
			<INPUT type="hidden" name="hidKensakuHoukou">
			<INPUT type="hidden" name="hidRcdNumber"   value="<%= agintRcdNum %>">
			<INPUT type="hidden" name="hidShiharaibi"  value="<%= agstrShiharaibi %>">
			<INPUT type="hidden" name="hidHyoujiKensu" value="<%= agintHyoujiKensu %>">
			<INPUT type="hidden" name="hidSelected"    value="<%= request("hidSelected")%>">
			<INPUT type="hidden" name="selShiiresaki"  value="<%= request("selShiiresaki")%>">
			<INPUT type="hidden" name="hidSort"        value="<%= request("hidSort")%>">
		</FORM>

	</BODY>
	</HTML>
	
	
<script Language="JavaScript">
<!--

	//ページ遷移
	function asjMovePage(xNum,vFlg)
	{
		//前のデータ→2　次のデータ→1
		frmNextPage.hidKensakuHoukou.value=vFlg;
		frmNextPage.hidRcdNumber.value=xNum;
		frmNextPage.submit();
	}

	
-->
</script>
	
<%
end sub
%>

<%
Sub KekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************
dim apstrYobiNm
	%>
	<table WIDTH="590px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = Buying_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = Buying_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = Buying_TABLE_BORDERCOLORLIGHT %>>
	<form method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
    <input type="hidden" name="hidHyoujiKensu">
	<input type="hidden" name="hidSort" value="<%=request("hidSort")%>">		
		<tr bgcolor=<% = Buying_TABLE_TITLE %> height="26px">
			<td noWrap width="120px" ALIGN="center"><font color="white">支払日</font></td>
			<td noWrap width="80px"  ALIGN="center"><font color="white">支払先コード</font></td>
			<td noWrap width="230px" ALIGN="center"><font color="white">支払先名</font></td>
			<td noWrap width="80px"  ALIGN="center"><font color="white">伝票番号</font></td>
			<td noWrap width="80px"  ALIGN="center"><font color="white">支払金額</font></td>
		</tr>
<%
		for aglngIdx = 0 to ubound(agstrTblData,2)

			'曜日名取得
			select case weekday(agstrTblData(0,aglngIdx))
				case 1
					apstrYobiNm = " (日)"	
				case 2
					apstrYobiNm = " (月)"	
				case 3
					apstrYobiNm = " (火)"	
				case 4
					apstrYobiNm = " (水)"	
				case 5
					apstrYobiNm = " (木)"	
				case 6
					apstrYobiNm = " (金)"	
				case 7
					apstrYobiNm = " (土)"	
			end select
%>
			<tr bgcolor="<% = Buying_TABLE_FIELD %>" height="26px">
				<td noWrap ALIGN="center"><%= cfSetSpace(agstrTblData(0,aglngIdx)) %><%=apstrYobiNm%></td>
				<td noWrap ALIGN="right"><%= cfSetSpace(agstrTblData(5,aglngIdx)) %></td>
				<td noWrap ALIGN="left"><%= cfSetSpace(agstrTblData(2,aglngIdx)) %></td>
				<td noWrap ALIGN="right">
				<A href="javascript:parent.fraCommand.asOpenWin(<%="'" & agstrTblData(0,aglngIdx) & "'"%>,<%=agstrTblData(1,aglngIdx)%>,<%="'" & agstrTblData(2,aglngIdx) & "'"%>,<%=agstrTblData(3,aglngIdx)%>,0);">
				<%= cfSetSpace(agstrTblData(3,aglngIdx)) %></a></td>
				<td noWrap ALIGN="right"><%= cfSetSpace(formatnumber(agstrTblData(4,aglngIdx),0,-1,0,-1)) %></td>
			</tr>
<%
		next
%>
	</FORM>
	</table>
<%
end sub
%>

<%
Sub asTyokudenHTML
		
		'伝票チェック
		xSQL=" SELECT 伝票番号 FROM K_支払伝票HF WHERE 企業CD=" & aglngKigyoCd & _
			 " AND 伝票番号 =" & agstrDenpyoNo
				
		xResultFlg = cfMkArraySearchData(xSQL,aglngDataTotal,agstrTblData,false)
		
		select case  xResultFlg
		case SQL_DATA_NONE 
			agstrErrStr = "伝票番号(" & agstrDenpyoNo & ")は存在しません"
			call ErrorHTML(agstrErrStr)	
			exit sub
		
		case SQL_NG
			call ErrorHTML("データベースエラー(管理者に問い合わせてください)")
            call csOutputLogTxt(err.number, "asTyokudenHTML(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gkf070")
			exit sub
		end select
%>		
	<body onload="parent.fraCommand.asOpenTyokuden();">
		<form action="" name="frmTyokuden" method="post" target="">
			<input type="hidden" name="hidShiharaibi" value="<%=request("hidShiharaibi")%>">	
			<input type="hidden" name="hidShiharaiCd" value="<%=request("hidShiharaiCd")%>">	
			<input type="hidden" name="hidShiharaiNm" value="<%=request("hidShiharaiNm")%>">	
			<input type="hidden" name="hidDenpyouNo"  value="<%=request("hidDenpyouNo")%>">	
			<input type="hidden" name="hidPhase"      value="<%=request("hidPhase")%>">	
		</form>
	</body>
<%
end sub
%>

<%
Sub NullHTML()
'************************************************************************
'*  関数名　　: Sub NullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　:2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************

	'HTML作成
	%>
	<body>
	
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong>検索データはありませんでした<strong></font>
	</td></tr>
	</table>
	</center>
	
	</body>
	</html>
	<%
end sub
%>

<%
Sub ErrorHTML(apErrMsg)
'************************************************************************
'*  関数名　　: Sub ErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　:2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************

	'HTML作成
%>
	<body>

	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong><%=apErrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
<%
end sub
%>

<%
Function afAutoInsert()
'************************************************************************
'*  関数名　　: Function afAutoInsert() 
'*  版数　　　: 001
'*  機能概要　: 伝票自動起票
'*  引数　　　: 無し
'*  戻り値　　: true 正常　false 異常
'*  備考　　　:
'*  更新履歴　: 2012/01/16 rev 12.01.16 新規作成：支払伝票自動起票機能追加 by 酒匂
'*  　　　　　: 2012/05/08 rev 12.5.8   仕入伝票のselectに支払ｻｲﾄが考慮されていなかったので対応 by 土井
'*            : 2019/04/08 rev 19.04.08 No.18_015 軽減税率対応(s-57) by 川浪
'************************************************************************

	Dim xIdx
	Dim xSql
	Dim xarrSyukusaiDataTbl()	'M_祝祭日データ保持配列
	Dim xintSyukusaiDataCnt		'M_祝祭日データ件数
	Dim xIdxSyukusai			'M_祝祭日用ﾙｰﾌﾟｶｳﾝﾀ
	Dim xarrKSDataTbl()		'M_企業仕入先データ保持配列
	Dim xintKSDataCnt		'M_企業仕入先データ件数
	Dim xarrTempDataTbl()	'一時データ保持配列
	Dim xintTempDataCnt		'一時データ件数
	Dim xcurZandaka			'残高金額
	Dim xblnDispKigyoInfo	'企業情報表示フラグ
	'M_企業仕入先別データ
	Dim xstrKSShiireCd		'仕入先CD
	Dim xintKSShimeDay		'締日
	Dim xintKSPaySite		'支払サイト
	Dim xstrKSPayDate		'支払日
	Dim xstrKSPayKubun		'支払区分（1:土日祝祭日前 2:土日祝祭日明け 0:土日祝祭日考慮しない）
	Dim xstrKSPayHouhou		'支払方法
	'支払日ループ用データ
	Dim xstrPayDate			'支払日
	Dim xstrShimeDate		'締日		
	'その他データ
	Dim xstrKaikakeShimeDate	'買掛締年月日
	Dim xcurKaikakeZan		'当月買掛残高
	Dim xcurShiireMoney		'仕入金額
	Dim xcurPayMoney		'支払金額
	Dim xintDenpyoNo        '伝票番号
	Dim xintAddDay          '支払日調整用（1or-1)
	Dim xHeijituFlg			'平日判定用
	Dim xblnDenpyoKihyoFlg  '伝票起票有無判定用
	Dim xblnShimeZumi       '買掛締、買掛仮締判定用
	
On Error Resume Next
	
	afAutoInsert = false 
	
	apstrSysDate = cfSetDatetime()
	
 	'支払日検索開始日
 	agstrShiharaibiFrom = Request("selShiharaibi_Year") & "/" & right("0" & Request("selShiharaibi_Month"),2) & "/01"
 	'支払日検索終了日
 	agstrShiharaibiTo = cfGetLastDate(agstrShiharaibiFrom)	
	
	
	'M_祝祭日のデータを取得（ずれこむ可能性があるため前後含む３ヶ月分取得）
	xSql = ""
	xSql = xSql & "SELECT 年月日 FROM M_祝祭日 "
	xSql = xSql & " WHERE 年月日 between '" & Format(DateAdd("m", -1, agstrShiharaibiFrom), "yyyy/mm/dd") & "'"
	xSql = xSql & "                  and '" & Format(DateAdd("m",  1, agstrShiharaibiTo),   "yyyy/mm/dd") & "'"
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintSyukusaiDataCnt, xarrSyukusaiDataTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afAutoInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkｆ070")
			Call ErrorHTML("データベースエラー(管理者に問い合わせてください)")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
	End Select	
	
	'M_企業仕入先のデータを取得
	xSql = ""
	xSql = xSql & "SELECT M_企業仕入先.仕入先CD"
	xSql = xSql & "     , M_企業仕入先.締日"
	xSql = xSql & "     , M_企業仕入先.支払サイト"
	xSql = xSql & "     , M_企業仕入先.支払日"
	xSql = xSql & "     , M_企業仕入先.支払区分"
	xSql = xSql & "     , M_企業仕入先.支払方法"
	xSql = xSql & "  FROM M_企業仕入先"
	xSql = xSql & " WHERE M_企業仕入先.企業CD = " & aglngKigyoCd
    xSql = xSql & " and 残高管理区分=1"
	if request("hidSelected") = "" then
		xSql = xSql & " AND M_企業仕入先.仕入先CD in ( " & request("selShiiresaki") & ")"  
    end if	
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業仕入先.仕入先CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintKSDataCnt, xarrKSDataTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afAutoInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkf070")
			Call ErrorHTML("データベースエラー(管理者に問い合わせてください)")
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			Call ErrorHTML("検索データはありませんでした")
			Exit Function
	End Select
		
	xblnDenpyoKihyoFlg = false

	objConn.BeginTrans	'トランザクション開始
			
	
	'▼▼▼▼▼▼ M_企業仕入先データ毎ループ - ここから ▼▼▼▼▼▼
	For xIdx = 0 To xintKSDataCnt - 1
		
		'M_企業仕入先別変数にデータセット
		xstrKSShiireCd  = Trim(CStr(xarrKSDataTbl(0, xIdx)))
		xintKSShimeDay  = CInt(Trim(CStr(xarrKSDataTbl(1, xIdx))))
		xintKSPaySite   = CInt(Trim(CStr(xarrKSDataTbl(2, xIdx))))
		xstrKSPayDate   = CInt(Trim(CStr(xarrKSDataTbl(3, xIdx))))
		xstrKSPayKubun  = CInt(Trim(CStr(xarrKSDataTbl(4, xIdx))))
		xstrKSPayHouhou = CInt(Trim(CStr(xarrKSDataTbl(5, xIdx))))
			
		'変数初期化
		xcurZandaka = 0
		xcurKaikakeZan = 0
		xcurShiireMoney = 0
		xcurPayMoney = 0
			
		'支払日を求める
		If xstrKSPayDate = 99 Then
			'月末の場合
			xstrPayDate = Format(DateAdd("d", -1, DateAdd("m", 1, Left(agstrShiharaibiFrom, 8) & "01")), "yyyy/mm/dd")
		Else
			'月末以外の場合
			xstrPayDate = Left(agstrShiharaibiFrom, 8) & Right("00" + cstr(xstrKSPayDate), 2)
		End If
		
		'支払区分により支払日調整
		Select Case xstrKSPayKubun
		Case 0		'土日祝祭日考慮しない
			xintAddDay = 0
		Case 1		'土日祝祭日前
			xintAddDay = -1
		Case 2		'土日祝祭日明け
			xintAddDay = 1
		End Select
		
		If xintAddDay <> 0 then

			'平日になるまで日付を調整
			xHeijituFlg = false
			Do while xHeijituFlg = false 
				
				xHeijituFlg = True
			
				'曜日判定
				Select Case Weekday(xstrPayDate)
				Case 1,7  '土日→日付をずらす
					xstrPayDate	= Format(DateAdd("d", xintAddDay, xstrPayDate), "yyyy/mm/dd")
					xHeijituFlg = false 
				Case Else 
					'祝祭日かどうか判定
					For xIdxSyukusai = 0 to xintSyukusaiDataCnt -1
						If xstrPayDate = xarrSyukusaiDataTbl(0,xIdxSyukusai) then
							'祝祭日→日付をずらす
							xstrPayDate	= Format(DateAdd("d", xintAddDay, xstrPayDate), "yyyy/mm/dd")
							xHeijituFlg = False
							Exit For
						End If
					Next				
				End Select
			Loop
		End if
		
						
		'締日を求める
		If xintKSShimeDay = 99 Then
			'月末の場合
			If xintKSPaySite = 0 Then
				'支払サイトが0の場合
				xstrShimeDate = Format(DateAdd("d", -1, DateAdd("m", 1, Left(agstrShiharaibiFrom, 8) & "01")), "yyyy/mm/dd")
			Else
				'支払サイトが0以外の場合
				xstrShimeDate = Format(DateAdd("m", -1 * xintKSPaySite, agstrShiharaibiFrom), "yyyy/mm/dd")
				xstrShimeDate = Format(DateAdd("d", -1, DateAdd("m", 1, Left(xstrShimeDate, 8) & "01")), "yyyy/mm/dd")
			End If
		Else
			'月末以外の場合
			xstrShimeDate = Format(DateAdd("m", -1 * xintKSPaySite, agstrShiharaibiFrom), "yyyy/mm/dd")
			xstrShimeDate = Left(xstrShimeDate, 8) & Right("00" & cstr(xintKSShimeDay), 2)				
		End If
	
	
		'支払日が買掛締済かどうかの判定（買掛締済の場合は伝票作成しない）
		xSql = ""
		xSql = xSql & "SELECT 買掛締年月日"
		xSql = xSql & "  FROM S_買掛締F"
		xSql = xSql & " WHERE 企業CD       =  " & aglngKigyoCd
		xSql = xSql & "   AND 仕入先CD     =  " & xstrKSShiireCd
		xSql = xSql & "   AND 買掛締年月日>= '" & xstrPayDate & "'"
		'SQL実行
		Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afAutoInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkf070")
			Call ErrorHTML("データベースエラー(管理者に問い合わせてください)")
			objConn.RollbackTrans 'ロールバック
			Exit Function
			
		Case SQL_SUCCESS                '買掛締済
			xblnShimeZumi = true
			
		Case SQL_DATA_NONE,SQL_DATA_DEL '買掛締未
		
			'支払日が買掛仮締済かどうかの判定（買掛仮締済の場合は伝票作成しない）
			xSql = ""
			xSql = xSql & "SELECT 買掛締年月日"
			xSql = xSql & "  FROM S_買掛仮締F"
			xSql = xSql & " WHERE 企業CD       =  " & aglngKigyoCd
			xSql = xSql & "   AND 仕入先CD     =  " & xstrKSShiireCd
			xSql = xSql & "   AND 買掛締年月日>= '" & xstrPayDate & "'"
			'SQL実行
			Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)	
			Case SQL_NG
				Call csOutputLogTxt(err.number, "afAutoInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkf070")
				Call ErrorHTML("データベースエラー(管理者に問い合わせてください)")
				objConn.RollbackTrans 'ロールバック
				Exit Function
			Case SQL_SUCCESS                '買掛仮締済
				xblnShimeZumi = true
				
			Case SQL_DATA_NONE,SQL_DATA_DEL '買掛仮締未
				xblnShimeZumi = false
			End Select
			
		End Select
	
	
		'買掛締,買掛仮締ともに未
		If xblnShimeZumi = false then
														
			'S_買掛締Fデータを取得
			xSql = ""
			xSql = xSql & "SELECT TOP 1 "
			xSql = xSql & "       IsNull(S_買掛締F.買掛締年月日, ' ')"
			xSql = xSql & "     , IsNull(S_買掛締F.当月買掛残高, 0)"
			xSql = xSql & "  FROM S_買掛締F"
			xSql = xSql & " WHERE 企業CD       =  " & aglngKigyoCd
			xSql = xSql & "   AND 仕入先CD     =  " & xstrKSShiireCd
			If afIsEndOfMonth(xstrShimeDate) Then
				xSql = xSql & " AND 買掛締年月日 <= '" & Left(xstrShimeDate, 8) & "99'"
			Else
				xSql = xSql & " AND 買掛締年月日 <= '" & xstrShimeDate & "'"
			End If
			xSql = xSql & " ORDER BY 買掛締年月日 desc"

			'SQL実行
			Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)	
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afAutoInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkf070")
					Call ErrorHTML("データベースエラー(管理者に問い合わせてください)")
					objConn.RollbackTrans 'ロールバック
					Exit Function
				Case SQL_DATA_NONE,SQL_DATA_DEL
					xstrKaikakeShimeDate = ""
					xcurKaikakeZan       = 0
				Case SQL_SUCCESS
					xstrKaikakeShimeDate = Trim(CStr(xarrTempDataTbl(0, 0)))
					xcurKaikakeZan       = CCur(Trim(CStr(xarrTempDataTbl(1, 0))))
					If xstrKaikakeShimeDate <> "" Then
						If Right(xstrKaikakeShimeDate, 2) = "99" Then
							'末日を設定
							xstrKaikakeShimeDate = Format(DateAdd("d", -1 , DateAdd("m", 1, Left(xstrKaikakeShimeDate, 8) & "01")), "yyyy/mm/dd")
						End If
					End If
			End Select
			
			
			'締日に買掛締データ無し
			If xstrKaikakeShimeDate < xstrShimeDate Then 
						
				'最終買掛締から支払日までのS_仕入伝票HFのデータを集計
				xSql = ""
				xSql = xSql & "SELECT SUM(CASE 伝票区分 WHEN 1 THEN -伝票合計金額 ELSE 伝票合計金額 END)"
				xSql = xSql & "     + SUM(CASE 伝票区分 WHEN 1 THEN -伝票外税消費税金額 ELSE 伝票外税消費税金額 END)" 
				xSql = xSql & "  FROM S_仕入伝票HF"
				xSql = xSql & " WHERE 企業CD     =  " & aglngKigyoCd
				xSql = xSql & "   AND 仕入先CD   =  " & xstrKSShiireCd
				xSql = xSql & "   AND 支払区分   = 0"
				If xstrKaikakeShimeDate <> "" Then
					xSql = xSql & "   AND 精算仕入日 > '" & xstrKaikakeShimeDate & "'"
				End If
				'Rev 12.5.8 支払ｻｲﾄが考慮されていなかったので対応
				'xSql = xSql & "   AND 精算仕入日 <= '" & xstrPayDate & "'"
				If afIsEndOfMonth(xstrShimeDate) Then
					xSql = xSql & " AND 精算仕入日 <= '" & Left(xstrShimeDate, 8) & "99'"
				Else
					xSql = xSql & " AND 精算仕入日 <= '" & xstrShimeDate & "'"
				End If
				xSql = xSql & " GROUP BY"
				xSql = xSql & "       企業CD, 仕入先CD"
				'SQL実行
				Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)	
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afAutoInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkf070")
						Call ErrorHTML("データベースエラー(管理者に問い合わせてください)")
						objConn.RollbackTrans 'ロールバック
						Exit Function
					Case SQL_DATA_NONE,SQL_DATA_DEL
						xcurShiireMoney    = 0
					Case SQL_SUCCESS
						xcurShiireMoney    = CCur(Trim(CStr(xarrTempDataTbl(0, 0))))
				End Select
				
			End If
			
			'買掛締以降のK_支払伝票HFのデータを集計
			xSql = ""
			xSql = xSql & "SELECT SUM(伝票合計金額)" 
			xSql = xSql & "  FROM K_支払伝票HF"
			xSql = xSql & " WHERE 企業CD   =  " & aglngKigyoCd
			xSql = xSql & "   AND 仕入先CD =  " & xstrKSShiireCd
			If xstrKaikakeShimeDate <> "" Then
				xSql = xSql & "   AND 支払日   > '" & xstrKaikakeShimeDate & "'"
			End If
			xSql = xSql & " GROUP BY"
			xSql = xSql & "       企業CD, 仕入先CD"
			'SQL実行
			Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)	
				Case SQL_NG
					Call csOutputLogTxt(err.number, "afAutoInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkf070")
					Call ErrorHTML("データベースエラー(管理者に問い合わせてください)")
					objConn.RollbackTrans 'ロールバック
					Exit Function
				Case SQL_DATA_NONE,SQL_DATA_DEL
					xcurPayMoney = 0
				Case SQL_SUCCESS
					xcurPayMoney = CCur(Trim(CStr(xarrTempDataTbl(0, 0))))
			End Select
				
			'残高=当月買掛残高（買掛締F）+ 仕入金額 - 支払金額
			xcurZandaka = xcurKaikakeZan + xcurShiireMoney - xcurPayMoney
							
							
			'残高金額が0以上の場合、支払伝票を起票
			If xcurZandaka > 0 then
							
				'最新伝票番号取得
				xSql = ""
				xSql = xSql & " select 支払最終伝票番号,支払終了伝票番号,支払開始伝票番号"
				xSql = xSql & " from M_企業"
				xSql = xSql & " Where 企業CD=" & aglngKigyoCd	

				Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)	
					Case SQL_NG
						Call csOutputLogTxt(err.number, "afAutoInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkf070")
						Call ErrorHTML("データベースエラー(管理者に問い合わせてください)")
						objConn.RollbackTrans 'ロールバック
						Exit Function
					Case SQL_DATA_NONE,SQL_DATA_DEL
					Case SQL_SUCCESS
				End Select	
	
				if clng(xarrTempDataTbl(0, 0)) >= clng(xarrTempDataTbl(1, 0)) then
					xintDenpyoNo = clng(xarrTempDataTbl(2, 0))	   '支払開始伝票番号
				else
					xintDenpyoNo = clng(xarrTempDataTbl(0, 0)) + 1 '支払最終伝票番号+1
				end if
							
							
				'K_支払伝票HF登録
				xSql = ""
				xSql = xSql & "INSERT INTO K_支払伝票HF"
				xSql = xSql & "( 企業CD"
 				xSql = xSql & " ,伝票番号"
				xSql = xSql & " ,仕入先CD"
				xSql = xSql & " ,支払日"
				xSql = xSql & " ,伝票合計金額"
				xSql = xSql & " ,ﾕｰｻﾞID"
				xSql = xSql & " ,更新日付"
				xSql = xSql & ")VALUES("
				xSql = xSql & "  " & aglngKigyoCd
				xSql = xSql & ", " & xintDenpyoNo
				xSql = xSql & ", " & xstrKSShiireCd
				xSql = xSql & ",'" & xstrPayDate & "'"
				xSql = xSql & ", " & xcurZandaka
				xSql = xSql & ",'" & Session("LogonID") & "'"
				xSql = xSql & ",'" & apstrSysDate & "')" 
		
				'SQL実行
				objConn.execute xSql
				If err <> 0 Then
					Call csOutputLogTxt(err.number, "afAutoInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkf070")
					Call ErrorHTML("データベースエラー(管理者に問い合わせてください)")
					objConn.RollbackTrans 'ロールバック
					Exit Function
				End If
							
							
				'K_支払伝票MF登録
				xSql = ""
				xSql = xSql & "INSERT INTO K_支払伝票MF"
				xSql = xSql & "( 企業CD"
				xSql = xSql & " ,伝票番号"
				xSql = xSql & " ,行番号"
				xSql = xSql & " ,支払方法"
				xSql = xSql & " ,支払金額"
				xSql = xSql & " ,手形番号"
				xSql = xSql & " ,手形満期日"
				xSql = xSql & " ,ﾕｰｻﾞID"
				xSql = xSql & " ,更新日付"
				xSql = xSql & ")VALUES("
				xSql = xSql & "  " & aglngKigyoCd
				xSql = xSql & ", " & xintDenpyoNo
				xSql = xSql & ",1"
				xSql = xSql & ", " & xstrKSPayHouhou
				xSql = xSql & ", " & xcurZandaka
				xSql = xSql & ",Null"
				xSql = xSql & ",''"				
				xSql = xSql & ",'" & Session("LogonID") & "'"
				xSql = xSql & ",'" & apstrSysDate & "')" 
							
				'SQL実行
				objConn.execute xSql
				If err <> 0 Then
					Call csOutputLogTxt(err.number, "afAutoInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkf070")
					Call ErrorHTML("データベースエラー(管理者に問い合わせてください)")
					objConn.RollbackTrans 'ロールバック
					Exit Function
				End If				
							
							
				'支払最終伝票番号更新
				xSql = ""
				xSql = xSql & "UPDATE M_企業 SET"
				xSql = xSql & " 支払最終伝票番号=" & xintDenpyoNo
				xSql = xSql & " ,ﾕｰｻﾞID='" & Session("LogonID") & "'"
				xSql = xSql & " ,更新日付='" & apstrSysDate & "'" 
				xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
									
				'SQL実行
				objConn.execute xSql
				If err <> 0 Then
					Call csOutputLogTxt(err.number, "afAutoInsert(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "gkf070")
					Call ErrorHTML("データベースエラー(管理者に問い合わせてください)")
					objConn.RollbackTrans 'ロールバック
					Exit Function
				End If
				
				xblnDenpyoKihyoFlg = true
							
			End If	 '(支払伝票起票) - 【End】
										
		End If   '(買掛締、買掛仮締ともに未の場合のみ処理実行) - 【End】	
						
	Next
	'▲▲▲▲▲▲▲ M_企業仕入先データ毎ループ - ここまで ▲▲▲▲▲▲▲
		
	'コミット
	objConn.CommitTrans
	
	'１件も伝票起票されなかった場合→エラーメッセージ表示
	If xblnDenpyoKihyoFlg = false Then
		Call ErrorHTML("自動生成対象データはありませんでした")
		Exit function
	End If			
	
	afAutoInsert = true

end Function
%>
<%
Function afIsEndOfMonth(vstrDate)
'************************************************************************
'*  関数名      : Function afIsEndOfMonth()
'*  版数        : 001
'*  機能概要    : 指定日付が月末の日付かどうか判断
'*  引数        : vstrDate:日付(yyyy/mm/dd)
'*  戻り値      : True:月末 False:月末ではない
'*  備考        :
'*  更新履歴　  : 2012/01/16 rev 12.01.16 新規作成：支払伝票自動起票機能追加 by 酒匂
'************************************************************************
	Dim xstrTemp
	
On Error Resume Next
	
	xstrTemp = Format(DateAdd("d", -1, DateAdd("m", 1, Left(vstrDate, 8) & "01")), "yyyy/mm/dd")
	
	afIsEndOfMonth = (xstrTemp = vstrDate)
	
	err.Clear
End Function
%>

<script Language="JavaScript">
<!--
	//ボタン使用可能に
	parent.fraCommand.afjAbled(); 
	
-->
</script>