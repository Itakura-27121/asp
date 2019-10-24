<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : n_header.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  更新履歴　　　: 2008/12/04 Ver 8.11.13 確定フラグの追加/桁数修正/閉店店舗対応 by 北原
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
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
</head>

<script language="javascript">
<!--

	history.forward(); 

-->
</script>

<%	
	Dim aplntIdx				'カウンタ
    Dim apintKigyoCd            '企業コード
    Dim apintTenpoCd            '店舗コード
    Dim apintTenpoNm            '店舗名称
	Dim apintTenpoKbn           '店舗区分（0:店舗 1:本部 2:配送部門）
	Dim apintTenpoCnt			'店舗件数
	Dim apstrTenpoTbl()			'店舗名格納配列
	Dim apstrSysDate            'システム日付
	Dim apintZandaka            '現在残高
	Dim apintZandakaTbl()
	Dim apintZandakaCnt
    Dim apintKakuteiFlg         '確定フラグ
	Dim apintShinkiFlg          '新規=0;既存=1 

	call cfFormatNumber

    call Main

 
Sub Main()

	apintKigyoCd=Session("wk_ComCD")
	apstrSysDate=cfSetDatetime
	
	'新規かどうか（新規=0;既存=1）
	if cstr(request("hidShinki"))="" then
		apintShinkiFlg = 0
	else
		apintShinkiFlg = cint(request("hidShinki"))
	end if
		
	'DB接続
	if cfConnectDatabase = false then exit sub
	
	if apintShinkiFlg = 0 then
	'新規登録時
	
		apintTenpoCd=Session("wk_BrcCD")
		apintTenpoNm=Session("wk_BrcName") 
			
		'店舗区分取得（0:店舗 1:本部 2:配送部門）
		if Not (afGetTenpoKbn()) then exit sub

		'本部にてログイン時
		if cint(apintTenpoKbn) = 1 then
			'検索条件の店舗データ取得
			if Not (afGetTenpo()) then exit sub
		end if
		
		apintZandaka = request("hidZandaka")
		
	else
	
	'既存伝票表示時
		apintTenpoCd=trim(request("hidTenpoCd"))
		apintTenpoNm=trim(request("hidTenpoNm"))
		apintTenpoKbn=cint(request("hidTenpoKbn"))
		
	end if

	'現在残高を引き継いでいない場合は取得
	if trim(request("hidZandaka")) = ""  then
		if not afGetZandaka then exit sub
	else
		apintZandaka = request("hidZandaka")
	end if	


	'DBクローズ
	call cfCloseDatabase 
	
	
	'HTML作成
	call asEditHtml	
	
end sub

%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: ログインユーザの店舗区分取得（0:店舗 1:本部 2:配送部門）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'************************************************************************
Dim xSql

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	xSql = "SELECT M_店舗.店舗区分 FROM M_店舗"
	xSql = xSql & " WHERE M_店舗.企業CD=" & apintKigyoCd 
	xSql = xSql & "   AND M_店舗.店舗CD=" & apintTenpoCd
			 
	select case cfGetSearchData(xSql,apintTenpoKbn,false)
	case SQL_NG
	'エラー
		call asErr_HTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afGetTenpoKbn(n_header.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErr_HTML("店舗マスタに必要な情報がありませんでした")
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpoKbn = true
	
End function
%>


<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  更新履歴　: 2008/12/04 Ver 8.11.13 閉店店舗対応 by 北原
'************************************************************************
Dim xSql	'SQL文

	afGetTenpo = false

	'店舗マスタからデータ取得	
	xSql = "SELECT M_店舗.店舗CD, M_店舗.店舗名称, M_店舗.FC区分 FROM M_店舗"
	xSql = xSql & " LEFT JOIN  M_企業修正 ON"
	xSql = xSql & " M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON"
	xSql = xSql & " M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " WHERE M_店舗.企業CD=" & apintKigyoCd 
	xSql = xSql & " AND M_店舗.店舗区分=0 "
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & Format(now,"yyyy/mm/dd") & "'"
	xSql = xSql & " ORDER BY M_店舗.店舗CD"
	
	select case cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(n_header.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
		call asErr_HTML("データベースエラー(管理者に問い合わせてください)")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErr_HTML("店舗マスタに必要な情報がありませんでした")
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpo = true
	
End function
%>

<%
function afGetZandaka()
'************************************************************************
'*  関数名　　: function afGetZandaka() 
'*  版数　　　: 001
'*  機能概要　: 現在の残高を取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'************************************************************************
Dim xSql
Dim xResult

afGetZandaka = false
	
	'店舗が決まっているとき
	if not (cint(apintShinkiFlg) = 0 and cint(apintTenpoKbn) = 1 ) then
	
		xSql = "select isnull(sum(残高),0) from ("
		'＋前回締時の当月残高
		xSql = xSql & "select isnull(当月残高,0) as 残高 from F_小口現金締F "
		xSql = xSql & "where 企業CD=" & apintKigyoCd
		xSql = xSql & "  and 店舗CD=" & apintTenpoCd
		xSql = xSql & "  and 締年月日=(select isnull(max(締年月日),'0000/00/00') from F_小口現金締F"
		xSql = xSql & "                where 企業CD=" & apintKigyoCd
		xSql = xSql & "                  and 店舗CD=" & apintTenpoCd & ") "
		'＋前回締後、入金額
		xSql = xSql & "union all "
		xSql = xSql & "select isnull(sum(convert(money,金額)),0) as 残高 from F_小口現金入金F "
		xSql = xSql & "where 企業CD=" & apintKigyoCd
		xSql = xSql & "  and 店舗CD=" & apintTenpoCd
		xSql = xSql & "  and 年月日 > (select isnull(max(締年月日),'0000/00/00') from F_小口現金締F"
		xSql = xSql & "                where 企業CD=" & apintKigyoCd 
		xSql = xSql & "                  and 店舗CD=" & apintTenpoCd & ") "
		'－前回締後、出金額
		xSql = xSql & "union all "
		xSql = xSql & "select -isnull(sum(金額),0) as 残高 from F_小口現金出金F "
		xSql = xSql & "where 企業CD=" & apintKigyoCd
		xSql = xSql & "  and 店舗CD=" & apintTenpoCd
		xSql = xSql & "  and 年月日 > (select isnull(max(締年月日),'0000/00/00') from F_小口現金締F"
		xSql = xSql & "                where 企業CD=" & apintKigyoCd
		xSql = xSql & "                  and 店舗CD=" & apintTenpoCd & ") "
		xSql = xSql & ") as WF_残高"

		xResult = cfGetSearchData(xSql, apintZandaka, false)
		
		select case xResult
		case SQL_DATA_NONE
		'データ無し処理（ないはず？）
			call asErr_HTML("検索対象データがありませんでした")
			exit function
		case SQL_NG
		'エラー
			call asErr_HTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afGetZandaka(n_header.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
			exit function
		case else

		end select	
	
	else

	'店舗が決まっていないとき（全店舗分取得）
	
		xSql = "select 店舗CD,isnull(sum(残高),0) from ("
		'＋前回締時の当月残高
		xSql = xSql & "select F_小口現金締F.店舗CD,isnull(当月残高,0) as 残高 "
		xSql = xSql & "from F_小口現金締F " 
		xSql = xSql & "inner join (select 企業CD,店舗CD,max(締年月日) as 締年月日 from F_小口現金締F "
		xSql = xSql & "            group by 企業CD,店舗CD) as 最終締年月日"
		xSql = xSql & "  on  F_小口現金締F.企業CD=最終締年月日.企業CD"
		xSql = xSql & "  and F_小口現金締F.店舗CD=最終締年月日.店舗CD"
		xSql = xSql & "  and F_小口現金締F.締年月日=最終締年月日.締年月日 "
		xSql = xSql & "where F_小口現金締F.企業CD=" & apintKigyoCd & " "

		'＋前回締後、入金額
		xSql = xSql & "union all "
		xSql = xSql & "select F_小口現金入金F.店舗CD,"
		xSql = xSql & "isnull(sum(case when F_小口現金入金F.年月日 <= 最終締年月日.締年月日 then 0 else convert(money,金額) end),0) as 残高 "
		xSql = xSql & "from F_小口現金入金F "
		xSql = xSql & "left join (select 企業CD,店舗CD,isnull(max(締年月日),'0000/00/00') as 締年月日 from F_小口現金締F"
		xSql = xSql & "           group by 企業CD,店舗CD) as 最終締年月日"
		xSql = xSql & "  on  F_小口現金入金F.企業CD=最終締年月日.企業CD"
		xSql = xSql & "  and F_小口現金入金F.店舗CD=最終締年月日.店舗CD "
		xSql = xSql & "where F_小口現金入金F.企業CD=" & apintKigyoCd & " "
		xSql = xSql & "group by F_小口現金入金F.店舗CD "

		'－前回締後、出金額
		xSql = xSql & "union all "
		xSql = xSql & "select F_小口現金出金F.店舗CD,"
		xSql = xSql & "isnull(sum(case when F_小口現金出金F.年月日 <= 最終締年月日.締年月日 then 0 else -金額 end),0) as 残高 "
		xSql = xSql & "from F_小口現金出金F "
		xSql = xSql & "left join (select 企業CD,店舗CD,isnull(max(締年月日),'0000/00/00') as 締年月日 from F_小口現金締F "
		xSql = xSql & "           group by 企業CD,店舗CD) as 最終締年月日"
		xSql = xSql & "  on  F_小口現金出金F.企業CD=最終締年月日.企業CD"
		xSql = xSql & "  and F_小口現金出金F.店舗CD=最終締年月日.店舗CD "

		xSql = xSql & "where F_小口現金出金F.企業CD=" & apintKigyoCd & " "
		xSql = xSql & "group by F_小口現金出金F.店舗CD "   

		xSql = xSql & ") as WK "
		xSql = xSql & "group by 店舗CD"
	
		xResult = cfMkArraySearchData(xSql,apintZandakaCnt,apintZandakaTbl,false)
		
		select case xResult
		case SQL_DATA_NONE
		'データ無し処理
			apintZandakaCnt = 0
		case SQL_NG
		'エラー
			call asErr_HTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afGetZandaka(n_header.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
			exit function
		case else
		end select
	
	end if



afGetZandaka = true

end function
%>

<%
Sub asEditHtml()
'************************************************************************
'*  関数名　　: function asEditHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  更新履歴　: 2008/11/12 Ver 8.11.13 確定フラグの追加/桁数修正 by 北原
'************************************************************************

Dim xIdx
Dim xIdxC
Dim xIdxR
Dim xDefaultDate
Dim xDisable

	xDisable = ""
	if cint(apintShinkiFlg) = 0 then
		'新規登録時
		xDefaultDate = apstrSysDate
	else
		'既存伝票表示時
		xDefaultDate = request("hidDate")
		xDisable = "disabled"
	end if

%>

<%if cint(apintShinkiFlg) = 0 and  cint(apintTenpoKbn) = 1 then '本部でかつ新規%>
<body onload="frmHeader.submit();asjSetZandaka(frmHeader.selTenpo.value);">
<% else %>
<body onload="frmHeader.submit();" onunload="//asCloseSubwin();">
<% end if %>    
<form action="n_meisai.asp" method="POST" name="frmHeader" target="fraMeisai_n" onsubmit="return false">
		
	<table width="575px" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">

<!--店舗名-->
		<tr height="25px">
			<td WIDTH="80px" align="left" bgcolor="<% = GF_TABLE_TITLE %>">
				<font color="white">店舗名</font>
			</td>
			<td WIDTH="220px" bgcolor="<% = GF_TABLE_FIELD %>" WIDTH="220px">
			
			<%if cint(apintShinkiFlg) = 0 and cint(apintTenpoKbn) = 1 then '本部でかつ新規%>
				<select name="selTenpo" style="WIDTH:100%" onchange="asjSetZandaka(this.value);parent.fraMeisai_n.asjReCompute();">
					<% for xIdx=0 to apintTenpoCnt-1 %>
					  <% if cstr(trim(request("hidTenpoCd"))) = cstr(apstrTenpoTbl(0,xIdx)) then%>
					    <option value="<%= apstrTenpoTbl(0,xIdx) %>" selected><% = apstrTenpoTbl(1,xIdx) %></option>
					  <% else%>
					    <option value="<%= apstrTenpoTbl(0,xIdx) %>"><% = apstrTenpoTbl(1,xIdx) %></option>
					  <% end if%>
					<% next %>
				</select>
			<% else %>
				<%=apintTenpoNm%>
				<input type="hidden" name="selTenpo" value="<%=apintTenpoCd%>">
			<% end if %>
			
			</td>
<!--伝票番号-->
			<td WIDTH="80px" align="left" bgcolor="<% = GF_TABLE_TITLE %>">
				<font color="white">伝票番号</font>
			</td>     
            <td WIDTH="185px" align="right" bgcolor="<% = GF_TABLE_FIELD %>"WIDTH="220px">
				&nbsp;<%=request("hidDenpyoNo") %>
		    </td>
		</tr>

<!--購入先名-->
		<tr height="25px">
			<td WIDTH="80px" bgcolor="<% = GF_TABLE_TITLE %>">
				<font color="white">購入先名</font>
			</td>
					
			<td bgcolor="<% = GF_TABLE_FIELD %>">
				<input type="text" name="txtKounyuSaki" maxlength=100 style="width:100%;" value="<%=request("hidKounyusaki")%>" <%=xDisable%>>
			</td>
<!--購入日-->
			<td WIDTH="80px" bgcolor="<% = GF_TABLE_TITLE %>">
				<font color="white">購入日</font>
			</td>
			
			<td bgcolor="<% = GF_TABLE_FIELD %>">
				<select size='1' name='selDateY' style='HEIGHT:20px; WIDTH:55px' <%=xDisable%>>
			<% for xIdx = datepart("yyyy",xDefaultDate)-2 to datepart("yyyy",xDefaultDate)+2	%>
				<% if ( xIdx = datepart("yyyy",xDefaultDate)) then	%>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
				<%else%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
				<% end if %>		
			<% next %>
				</select>年 
			<select size='1' name='selDateM' style='HEIGHT:20px; WIDTH:40px' <%=xDisable%>>
			<% for xIdx = 1 to 12	%>
				<% if (xIdx = datepart("m",xDefaultDate) ) then %>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
				<%else%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
				<% end if %>		
			<% next %>
				</select>月 	
				<select size='1' name='selDateD' style='HEIGHT:20px; WIDTH:40px' <%=xDisable%>>
			<% for xIdx = 1 to 31 %>
				<% if (xIdx = datepart("d",xDefaultDate) ) then %>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
				<%else%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
				<% end if %>		
			<% next %>
				</select>日
			</td>		
					        
<!--購入金額計-->
		<tr height="25px">
			<td WIDTH="80px" align="left" bgcolor="<% = GF_TABLE_TITLE %>">
				<font color="white">購入金額計</font>
			</td>
			<td align="right" bgcolor="<% = GF_TABLE_FIELD %>">
				<font id="idKingakuKei" color="black">
				<%if cstr(trim(request("hidKingaku"))) = "" then %>
					0
				<%else%>
					<%=formatnumber(request("hidKingaku"),0,-1,0,-1) %>
				<%end if%>
				</font>
			</td>
			<input type="hidden" name="hidKingakuKei">

<!--現在残高-->			
			<td WIDTH="80px" align="left" bgcolor="<% = GF_TABLE_TITLE %>">
				<font color="white">現在残高</font>
			</td>
			<td align="right" bgcolor="<% = GF_TABLE_FIELD %>" >
				
				<%if apintZandaka = "" then %>
					<font id="idZandaka" color="black">&nbsp;
				<%else%>
					<%if ccur(apintZandaka) < 0 then%>
					<font id="idZandaka" color="red"><%=formatnumber(apintZandaka,0,-1,0,-1) %>
					<%else%>
					<font id="idZandaka" color="black"><%=formatnumber(apintZandaka,0,-1,0,-1) %>
					<%end if%>				
				<%end if%>
				</font>
			</td>
			<input type="hidden" name="hidZandaka">
		</tr>
	</table>
	
	<input type="hidden" name="hidPhase"    value="0">
	<input type="hidden" name="hidTenpoCd"  value="<%=apintTenpoCd%>">
	<input type="hidden" name="hidTenpoKbn" value="<%=apintTenpoKbn%>">
	<input type="hidden" name="hidShinki"   value="<%=trim(apintShinkiFlg)%>">
	<input type="hidden" name="hidDenpyoNo" value="<%=request("hidDenpyoNo") %>">
	<input type="hidden" name="hidDate"     value="<%=trim(request("hidDate")) %>">
	<input type="hidden" name="hidShimeFlg" value="<%=trim(request("hidShimeFlg"))%>">
	<input type="hidden" name="hidKakuteiFlg" value="<%=request("hidKakuteiFlg") %>">
	
</form>
</td></tr></table>
</body>
</html>



<%'JAVA SCRIPT%>

<script language="javascript">
<!--
<%
call csFuncChkLength
call csFuncIsBlank 
%>

<%if cint(apintShinkiFlg) = 0 and cint(apintTenpoKbn) = 1  then%>

  　//店舗毎の現在残高を配列にｾｯﾄ
  　<% if apintZandakaCnt>0 then %>
		var xaryZandaka = new Array(1);
		for (xIdx = 0; xIdx <= 1 ; xIdx++){
			xaryZandaka[xIdx] = new Array(<%=apintZandakaCnt%>-1);
		}
	
		<% for xIdxC = 0 to 1  %>
			<% for xIdxR = 0 to apintZandakaCnt-1 %>
				xaryZandaka[<%=xIdxC%>][<%=xIdxR%>] = "<%=apintZandakaTbl(xIdxC,xIdxR)%>";
			<% next %>
		<% next %>
	<% end if %>
	
	//選択した店舗の現在残高を表示
	function asjSetZandaka(vTenpoCd){
	
		//一旦初期化
		idKingakuKei.innerText = '0';
		idZandaka.innerText = '0';
	
		<% if apintZandakaCnt>0 then %>
		for(xIdx = 0; xIdx < <%=apintZandakaCnt%>; xIdx++){
		
			if (xaryZandaka[0][xIdx]==vTenpoCd){
				frmHeader.hidZandaka.value = xaryZandaka[1][xIdx]
				if (xaryZandaka[1][xIdx]<0){
					idZandaka.color="red";
				}else{
					idZandaka.color="black";
				} 
				cfFormatNumber(frmHeader.hidZandaka,12,0,1,false);
				idZandaka.innerText = frmHeader.hidZandaka.value;
				return true;
			}
		}	
		idZandaka.innerText = '0';
		idZandaka.color="black";
		<% else %>
		idZandaka.innerText = '0';
		idZandaka.color="black";
		<% end if %>
	}

<%end if%>


//検索実行前、入力チェック
function afjHeaderChk(){

	//購入日
	<%csChkDate "frmHeader.selDateY","frmHeader.selDateM","frmHeader.selDateD"%>

	//購入先名
	if (csFuncIsBlank(frmHeader.txtKounyuSaki,"購入先")==false){return false};
	if (csFuncChkLength(frmHeader.txtKounyuSaki,44)==false){return false};	

	return true;
}

//-->
</script>

<%
end sub
%>

<%
Sub asErr_HTML(vErrMsg)
'************************************************************************
'*  関数名　　: Sub asErr_HTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errMsg=<% = vErrMsg %>&hidCd=2"
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>

<%
End Sub
%>
