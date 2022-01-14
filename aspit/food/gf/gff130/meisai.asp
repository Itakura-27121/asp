<%@ Language=VBScript %>
<% Option Explicit %>
<% 
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  機能概要　　　: 小口現金伝票の一覧を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  　　　　　　　: 2008/12/03 Ver 8.11.13 確定フラグの追加/金額桁数修正/店舗毎の締による修正 by 北原
'*  　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
<link rel="StyleSheet" type="text/css" href="<%= GF_StyleSheet %>">

<script Language="JavaScript">
<!--
    history.forward(); 
    function CommandRedrawOK()
    {
        parent.fraCommand.frmCommand.kensakuimg.removeAttribute("disabled");
        parent.fraCommand.frmCommand.kensakuimg.src="../images/kensakukaishi.gif";
        parent.fraCommand.frmCommand.kakuteiimg.removeAttribute("disabled");
        parent.fraCommand.frmCommand.kakuteiimg.src="../images/kakutei.gif";
    }
-->
</script>
</head>

<%
	
	Dim apintKigyoCd		'企業CD
	Dim apintKensakuHoukou  '検索方向
	Dim apintHyoujiKensu    '検索件数
	Dim apintRcdNum         '検索開始位置
	Dim apintResultFlg		'検索結果ﾌﾗｸﾞ
	Dim apintZandaka        '残高
	
	Dim apstrDenpyoTbl()	'伝票格納ﾃｰﾌﾞﾙ
	Dim apintDenpyoCnt		'伝票件数
	
	Const COL_KIGYOCD    = 0
	Const COL_TENPOCD    = 1
	Const COL_TENPONM    = 2
	Const COL_DATE       = 3
	Const COL_DENPYONO   = 4
	Const COL_KOUNYUSAKI = 5
	Const COL_KINGAKU    = 6
	Const COL_SHIMEFLG   = 7
	Const COL_KAKUTEIFLG = 8
    
	'メイン
	call Main
	
sub Main()

    '企業コードセット　
    apintKigyoCd=Session("wk_ComCD")
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'DB接続
	if cfConnectDatabase = false then
		exit sub
	end if
	
	'更新チェック(1;確定して前へ/次へﾎﾞﾀﾝ押下時 2;確定ﾎﾞﾀﾝ押下時)
	if request("hidUpdFlg") = "1" or request("hidUpdFlg") = "2" then
		'確定フラグ更新処理
		if not afUpdDenpyo then exit sub
	end if
	
	'確定ﾎﾞﾀﾝ押下時はHTMLを作成しない
	if request("hidUpdFlg") <> "2" then
	
		'対象の小口現金伝票を取得
		if not afGetDenpyo then exit sub
	
		if cint(request("hidTenpoKbn")) = 0 or request("selTenpo") <> "NOSELECT" then
			'現在残高取得
			if not afGetZandaka then exit sub
			
		end if

%>
<script language="javascript">
<!--
    CommandRedrawOK();
    //-->
</script>
<%

		'HTML文作成
		call asEditHTML
	
	end if
	
	'DBクローズ
	call cfCloseDatabase 

End sub
%>

<%
function afUpdDenpyo()
'************************************************************************
'*  関数名　　: function afUpdDenpyo() 
'*  版数　　　: 001
'*  機能概要　: 小口現金伝票の確定フラグ更新
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/11/28 Ver 8.11.10 新規作成 by 北原
'************************************************************************
Dim xSql               'SQL文
Dim xWhere             'WHERE文
Dim xIdx               '添字
Dim apstrKakuteiData   'データ格納テーブル
Dim xKigyoCd           '企業CD
Dim xTenpoCd           '店舗CD
Dim xDate              '年月日
Dim xDenpyoNo          '伝票NO
Dim xKakuteiFlg        '確定フラグ

afUpdDenpyo = false
    
    '画面ﾃﾞｰﾀの取得
    xKigyoCd=Split(Request("hidKigyoData"),", ")
    xTenpoCd=Split(Request("hidTenpoData"),", ") 
    xDate=Split(Request("hidDateData"),", ")
    xDenpyoNo=Split(Request("hidDenpyoData"),", ")
    xKakuteiFlg=Split(Request("hidKakuteiData"),", ")
    
    'ﾄﾗﾝｻﾞｸｼｮﾝ開始
    objConn.BeginTrans	
    
	for xIdx = 0 to ubound(xKigyoCd,1)
	    
	    '確定ﾌﾗｸﾞの取得
		xSql = "select isnull(F_小口現金出金F.確定ﾌﾗｸﾞ,9) "
		xSql = xSql & "from F_小口現金出金F "
		
		xWhere = "where F_小口現金出金F.企業CD=" & Trim(xKigyoCd(xIdx)) & " " 
		xWhere = xWhere & "and F_小口現金出金F.店舗CD=" & Trim(xTenpoCd(xIdx)) & " " 
		xWhere = xWhere & "and F_小口現金出金F.年月日='" & Trim(xDate(xIdx)) & "' "
		xWhere = xWhere & "and F_小口現金出金F.伝票番号=" & Trim(xDenpyoNo(xIdx)) & " "
		
		xSql = xSql & xWhere

		select case cfGetSearchData(xSql,apstrKakuteiData,false)
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		    objConn.RollbackTrans 'ロールバック
			call asMsgHTML("確定フラグ更新に失敗しました")
			call csOutputLogTxt(err.number, "afUpdDenpyo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
			exit function 
		case SQL_NG
		'エラー
		    objConn.RollbackTrans 'ロールバック 
			call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
			call csOutputLogTxt(err.number, "afUpdDenpyo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
			exit function
		end select
		
		'画面確定ﾌﾗｸﾞと取得確定ﾌﾗｸﾞの値が異なれば更新処理を行う
		if cstr(apstrKakuteiData) <> cstr(Trim(xKakuteiFlg(xIdx))) then

			xSql = "update F_小口現金出金F set "
			xSql = xSql & "F_小口現金出金F.確定ﾌﾗｸﾞ=" & Trim(xKakuteiFlg(xIdx)) & ", "
			xSql = xSql & "F_小口現金出金F.ﾕｰｻﾞID='" & Session("LogonID") & "', "
			xSql = xSql & "F_小口現金出金F.更新日付='" & cfSetDatetime() & "' "
		    xSql = xSql & xWhere
		    	
		    objConn.execute xSql
			
			if err <> 0 then
			    'ﾛｰﾙﾊﾞｯｸ
			    objConn.RollbackTrans  
				call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
				call csOutputLogTxt(err.number, "afUpdDenpyo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
				exit function
			end if		
		end if

	next
	
	'ｺﾐｯﾄ
	objConn.CommitTrans
	
	'確定ﾎﾞﾀﾝ押下時ﾒｯｾｰｼﾞ表示
	if request("hidUpdFlg") = "2" then 
		call asMsgHTML("更新が正常に終了しました")
	end if

afUpdDenpyo = true

end function
%>

<%
function afGetDenpyo()
'************************************************************************
'*  関数名　　: function afGetDenpyo() 
'*  版数　　　: 001
'*  機能概要　: 対象の小口現金伝票を取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  更新履歴　: 2008/12/03 Ver 8.11.13 確定フラグ追加/店舗毎の締による修正 by 北原
'************************************************************************
Dim xSql
Dim xDateFr
Dim xDateTo

afGetDenpyo = false

	xDateFr = request("selDateFrY") & "/" & right("0" & request("selDateFrM"),2) & "/" & right("0" & request("selDateFrD"),2)
	xDateTo = request("selDateToY") & "/" & right("0" & request("selDateToM"),2) & "/" & right("0" & request("selDateToD"),2)

	xSql = "select F_小口現金出金F.企業CD,"
	xSql = xSql & "F_小口現金出金F.店舗CD,"
	xSql = xSql & "M_店舗.店舗名称,"
	xSql = xSql & "F_小口現金出金F.年月日,"
	xSql = xSql & "F_小口現金出金F.伝票番号,"
	xSql = xSql & "F_小口現金出金F.購入先名,"
	xSql = xSql & "sum(F_小口現金出金F.金額),"
	xSql = xSql & "case when F_小口現金出金F.年月日<=isnull(F_小口現金締F.締年月日,'0000/00/00') "
	xSql = xSql & "	    then 1 else 0 end as 締済ﾌﾗｸﾞ, "
	xSql = xSql & "isnull(F_小口現金出金F.確定ﾌﾗｸﾞ,0)"
	xSql = xSql & "from F_小口現金出金F "
	xSql = xSql & "left join (select 企業CD,店舗CD,max(締年月日) as 締年月日 from F_小口現金締F"
	xSql = xSql & "		      where 企業CD=" & apintKigyoCd
	xSql = xSql & "			  group by 企業CD,店舗CD) as F_小口現金締F"
	xSql = xSql & "  on  F_小口現金出金F.企業CD=F_小口現金締F.企業CD "
	xSql = xSql & "  and F_小口現金出金F.店舗CD=F_小口現金締F.店舗CD "
	xSql = xSql & "left join M_店舗"
	xSql = xSql & "  on  F_小口現金出金F.企業CD=M_店舗.企業CD"
	xSql = xSql & "  and F_小口現金出金F.店舗CD=M_店舗.店舗CD "

'絞込み
	xSql = xSql & "where F_小口現金出金F.企業CD=" & apintKigyoCd 
	
	'購入日
	xSql = xSql & " and F_小口現金出金F.年月日 between '" & xDateFr & "' and '" & xDateTo & "'" 
	
	'店舗
	if cint(request("hidTenpoKbn")) = 0 or request("selTenpo") <> "NOSELECT" then
		xSql = xSql & " and F_小口現金出金F.店舗CD=" & request("selTenpo")
	end if
	
	'購入先名（部分一致）
	if request("txtKounyuSaki") <> "" then
		xSql = xSql & " and F_小口現金出金F.購入先名 like '%" & request("txtKounyuSaki") & "%'"
	end if
	
	'伝票番号
	if request("txtDenpyoFr") <> "" then
		xSql = xSql & " and F_小口現金出金F.伝票番号 >=" & request("txtDenpyoFr")
	end if
	if request("txtDenpyoTo") <> "" then
		xSql = xSql & " and F_小口現金出金F.伝票番号 <=" & request("txtDenpyoTo")
	end if
	
	'確認
	if cint(request("rdoKakunin")) = "1" then
		xSql = xSql & " and F_小口現金出金F.確定ﾌﾗｸﾞ = 1 " 
	end if
	if cint(request("rdoKakunin")) = "0" then
		xSql = xSql & " and F_小口現金出金F.確定ﾌﾗｸﾞ = 0 "
	end if
	
	xSql = xSql & "group by "
	xSql = xSql & "  F_小口現金出金F.企業CD,"
	xSql = xSql & "  F_小口現金出金F.店舗CD,"
	xSql = xSql & "  M_店舗.店舗名称,"	
	xSql = xSql & "  F_小口現金出金F.年月日,"
	xSql = xSql & "  F_小口現金出金F.伝票番号,"
	xSql = xSql & "  F_小口現金出金F.購入先名,"
	xSql = xSql & "  case when F_小口現金出金F.年月日<=isnull(F_小口現金締F.締年月日,'0000/00/00') "
	xSql = xSql & "	      then 1 else 0 end, "
	xSql = xSql & "	 F_小口現金出金F.確定ﾌﾗｸﾞ "
	
	xSql = xSql & "order by"
	xSql = xSql & "  F_小口現金出金F.店舗CD,"
	xSql = xSql & "  F_小口現金出金F.年月日,"
	xSql = xSql & "  F_小口現金出金F.伝票番号"	

	'検索開始レコード位置設定
	apintRcdNum=request("hidRcdNumber")
	
	'表示件数
	apintHyoujiKensu = cint(request("hidHyoujiKensu"))

	'検索方向（1;次へ 2;前へ）
	apintKensakuHoukou = cint(request("hidKensakuHoukou"))

	'検索データの取得
	apintResultFlg = cfMkSearchTbl(xSql,apintKensakuHoukou,apintHyoujiKensu,apintRcdNum,apintDenpyoCnt,apstrDenpyoTbl,false)
    
	select case apintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'検索データ総数設定
		apintDenpyoCnt = 0
		call asMsgHTML("検索対象データがありませんでした")
		exit function
	case SQL_NG
	'エラー
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afGetDenpyo(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
		exit function

	end select	

afGetDenpyo = true

end function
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
Dim xDateFr
Dim xDateTo

afGetZandaka = false

	xSql = "select isnull(sum(残高),0)  from ("
	'＋前回締時の当月残高
	xSql = xSql & "select isnull(当月残高,0) as 残高 from F_小口現金締F "
	xSql = xSql & "where 企業CD=" & apintKigyoCd
	xSql = xSql & "  and 店舗CD=" & request("selTenpo")
	xSql = xSql & "  and 締年月日=(select isnull(max(締年月日),'0000/00/00') from F_小口現金締F"
	xSql = xSql & "                where 企業CD=" & apintKigyoCd
	xSql = xSql & "                  and 店舗CD=" & request("selTenpo") & ") "
	'＋前回締後、入金額
	xSql = xSql & "union all "
	'xSql = xSql & "select isnull(sum(convert(numeric(8,2),金額)),0) as 残高 from F_小口現金入金F "
	xSql = xSql & "select isnull(sum(convert(money,金額)),0) as 残高 from F_小口現金入金F "
	xSql = xSql & "where 企業CD=" & apintKigyoCd
	xSql = xSql & "  and 店舗CD=" & request("selTenpo")
	xSql = xSql & "  and 年月日 > (select isnull(max(締年月日),'0000/00/00') from F_小口現金締F"
	xSql = xSql & "                where 企業CD=" & apintKigyoCd 
	xSql = xSql & "                  and 店舗CD=" & request("selTenpo") & ") "
    '－前回締後、出金額
	xSql = xSql & "union all "
	xSql = xSql & "select -isnull(sum(金額),0) as 残高 from F_小口現金出金F "
	xSql = xSql & "where 企業CD=" & apintKigyoCd
	xSql = xSql & "  and 店舗CD=" & request("selTenpo")
	xSql = xSql & "  and 年月日 > (select isnull(max(締年月日),'0000/00/00') from F_小口現金締F"
	xSql = xSql & "                where 企業CD=" & apintKigyoCd
	xSql = xSql & "                  and 店舗CD=" & request("selTenpo") & ") "
	xSql = xSql & ") as WF_残高"

	select case cfGetSearchData(xSql, apintZandaka, false)
	case SQL_DATA_NONE
	'データ無し処理（ないはず？）
		call asMsgHTML("検索対象データがありませんでした")
		exit function
	case SQL_NG
	'エラー
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afGetZandaka(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
		exit function
	case else

	end select	

afGetZandaka = true

end function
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
'*  更新履歴　: 2008/03/06 Ver 8.3.6   新規作成 by 大庭
'*  更新履歴　: 2008/11/28 Ver 8.11.13 確定フラグの追加/金額桁数修正 by 北原
'************************************************************************
	Dim xIdx
		
	Dim xButtonBack
	Dim xButtonNext
	
	Dim xButtonKakuteiBack '確定して前へボタン
	Dim xButtonKakuteiNext '確定して次へボタン
	
	Dim xCheckBoxDisable()  'ﾁｪｯｸﾎﾞｯｸｽDisabled制御
		
	'改ページボタン表示判別
	select case apintResultFlg
	'ボタン表示なし
	case BUTTON_NONE
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
		xButtonKakuteiBack="&nbsp;"
		xButtonKakuteiNext="&nbsp;"
	'最初のページ
	case BUTTON_NEXT
		xButtonBack="&nbsp;"	
		xButtonNext="<input type='button' value='次のデータ' name=btnAfter  style='WIDTH:90px' onclick='asjMovePage(" & apintRcdNum & ",1);'>"	
		xButtonKakuteiBack="&nbsp;"	
		xButtonKakuteiNext="<input type='button' value='確定して次へ' name=btnAfter  style='WIDTH:90px' onclick='hidUpdFlg.value=1;asjMovePage(" & apintRcdNum & ",1);'>"	
	'途中のページ
	case BUTTON_BOTH
		xButtonBack="<input type='button' value='前のデータ' name=btnBefore style='WIDTH:90px' onclick='asjMovePage(" & apintRcdNum & ",2);'>"	
		xButtonNext="<input type='button' value='次のデータ' name=btnAfter  style='WIDTH:90px' onclick='asjMovePage(" & apintRcdNum & ",1);'>"	
		xButtonKakuteiBack="<input type='button' value='確定して前へ' name=btnBefore style='WIDTH:90px' onclick='hidUpdFlg.value=1;asjMovePage(" & apintRcdNum & ",2);'>"	
		xButtonKakuteiNext="<input type='button' value='確定して次へ' name=btnAfter  style='WIDTH:90px' onclick='hidUpdFlg.value=1;asjMovePage(" & apintRcdNum & ",1);'>"	
	'最後のページ
	case BUTTON_BACK
		xButtonBack="<input type='button' value='前のデータ' name=btnBefore style='WIDTH:90px' onclick='asjMovePage(" & apintRcdNum & ",2);'>"	
		xButtonNext="&nbsp;"
		xButtonKakuteiBack="<input type='button' value='確定して前へ' name=btnBefore style='WIDTH:90px' onclick='hidUpdFlg.value=1;asjMovePage(" & apintRcdNum & ",2);'>"
		xButtonKakuteiNext="&nbsp;"	
	end select

	'確認ﾁｪｯｸﾎﾞｯｸｽDisabled制御(店舗もしくは締済時)
	redim xCheckBoxDisable(ubound(apstrDenpyoTbl,2))
	
	for xIdx = 0 to ubound(apstrDenpyoTbl,2)
		if cint(apstrDenpyoTbl(COL_SHIMEFLG, xIdx)) = 1 or request("hidTenpoKbn") = "0" then
			xCheckBoxDisable(xIdx) = "disabled"
		end if
	next
	
	%>
	
	<body onUnload="//asWindowChk();">
	<!--ページ遷移用フォームいどうしたど-->
	<form action="meisai.asp" method="post" name="frmNextPage" target="fraMeisai">
	
	<table WIDTH="900px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	
	
<% if cint(request("hidTenpoKbn")) = 0 or request("selTenpo") <> "NOSELECT" then %>

<!--残高（店舗指定時のみ表示）-->
	<tr><td align="center" valign="top">
	<table WIDTH="300px" ALIGN="right" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<%= GF_TABLE_BORDERCOLOR %>" bordercolordark="<%= GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<%=GF_TABLE_BORDERCOLORLIGHT %>">
		<tr HEIGHT="26px">
		<td bgcolor="<%= GF_TABLE_TITLE %>" WIDTH="100px"><font color="white">現在残高</font></td>
		<td bgcolor="<%= GF_TABLE_FIELD %>" ALIGN="right">
		<% 'ﾏｲﾅｽ時→赤
		  if ccur(apintZandaka) < 0 then %>
			<font color="red">
		<%else%>
			<font color="black">
		<%end if%>
			<strong><%=formatnumber(apintZandaka,0,-1,0,-1)%></strong></font>
		</td>
		</tr>
	</table>
	</td></tr>
	<tr><td height="10px"></td></tr>
	
<% end if%>

<!--ヘッダー部-->
	<tr><td align="center" valign="top">
	<table width="700px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
		<%if request("hidTenpoKbn") = 1 then%>
		<td align="center" width="100px"><%=xButtonKakuteiBack%></td>
		<%end if%>
		<td align="center" width="100px"><%=xButtonBack%></td>
		<td>
			<table WIDTH="500px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<%= GF_TABLE_BORDERCOLOR %>" bordercolordark="<%= GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<%=GF_TABLE_BORDERCOLORLIGHT %>">
				<tr>
				<td NOWRAP bgcolor="<%= GF_TABLE_TITLE %>" align="center">
				<font color="white">
					件数：<strong><%=apintDenpyoCnt %></strong>件（
				</font>
					
				<select name="selPage" style="WIDTH:45px" onchange="asjMovePage(<%=request("hidHyoujiKensu")%> * (this.value - 2),1);">
				<%for xIdx=1 to (clng(apintDenpyoCnt)+clng(apintHyoujiKensu)-1)\clng(apintHyoujiKensu)
					if xIdx = clng(apintRcdNum)/clng(apintHyoujiKensu)+1 then
						%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					else
						%><option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%></select>
				<font color="white">	
					 / <%= (apintHyoujiKensu + apintDenpyoCnt - 1)\apintHyoujiKensu %>ページ）
				</font>
				</td>
				</tr>
			</table>
		</td>
		<td align="center" width="100px"><%=xButtonNext%></td>
		<%if request("hidTenpoKbn") = 1 then%>
			<td align="center" width="100px"><%=xButtonKakuteiNext%></td>
		<%end if%>
		</tr>
	</table>
	</td></tr>
	
<!--明細部-->
	<tr><td align="center" valign="top">
	<table width="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<%= GF_TABLE_BORDERCOLOR %>" bordercolordark="<%= GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<%=GF_TABLE_BORDERCOLORLIGHT %>">

	<tr align="center" bgcolor="<%= GF_TABLE_TITLE %>"  HEIGHT="26px">
		<td width="100px"><font color="white">伝票番号</font></td>
		<td width="100px"><font color="white">購入日</font></td>
		<td width="200px"><font color="white">店舗名</font></td>
		<td width="400px"><font color="white">購入先名</font></td>
		<td width="100px"><font color="white">購入金額計</font></td>
		<td width="100px"><font color="white">確認</font></td>
	</tr>

<%for xIdx = 0 to ubound(apstrDenpyoTbl,2)%>

  <%'締済の日付はグレー表示%>
  <%if cint(apstrDenpyoTbl(COL_SHIMEFLG, xIdx)) = 0 then%>
	<tr HEIGHT="22px" bgcolor="<%= GF_TABLE_FIELD %>">
  <%else%>
	<tr HEIGHT="22px" bgcolor="silver">
  <%end if%>
  
		<td align="right">
			<a href="javascript:asOpenWin( <%=apstrDenpyoTbl(COL_TENPOCD,xIdx)%>,
										  '<%=apstrDenpyoTbl(COL_TENPONM,xIdx)%>',
										   <%=apstrDenpyoTbl(COL_DENPYONO,xIdx)%>,
										  '<%=apstrDenpyoTbl(COL_DATE,xIdx)%>',
										  '<%=apstrDenpyoTbl(COL_KOUNYUSAKI,xIdx)%>',
										   <%=apstrDenpyoTbl(COL_KINGAKU,xIdx)%>,
										   <%=apstrDenpyoTbl(COL_SHIMEFLG,xIdx)%>,		
										   <%=apstrDenpyoTbl(COL_KAKUTEIFLG,xIdx)%>);">
			<%=apstrDenpyoTbl(COL_DENPYONO, xIdx)%>
		</td>
	
		<td align="center"><%=apstrDenpyoTbl(COL_DATE,xIdx)%></td>
		<td align="left"  ><%=apstrDenpyoTbl(COL_TENPONM,xIdx)%></td>
		<td align="left"  ><%=apstrDenpyoTbl(COL_KOUNYUSAKI,xIdx)%></td>
		<td align="right" ><%=formatnumber(apstrDenpyoTbl(COL_KINGAKU, xIdx),0,-1,0,-1)%></td>
		<%if apstrDenpyoTbl(COL_KAKUTEIFLG, xIdx) = "1" then%>
			<td align="center"><input type="checkbox" name="chkKakunin" value="1" onclick="asjSetKakuteiData(<%=cint(xIdx)%>);" <%=xCheckBoxDisable(xIdx)%> checked></td>
		<%else%>
			<td align="center"><input type="checkbox" name="chkKakunin" onclick="asjSetKakuteiData(<%=cint(xIdx)%>);" <%=xCheckBoxDisable(xIdx)%>></td>
		<%end if%>
        <!--更新処理用データ保存-->
        <input type="hidden" name="hidKigyoData" value="<%=apstrDenpyoTbl(COL_KIGYOCD,xIdx)%>">
        <input type="hidden" name="hidTenpoData" value="<%=apstrDenpyoTbl(COL_TENPOCD,xIdx)%>">
        <input type="hidden" name="hidDateData" value="<%=apstrDenpyoTbl(COL_DATE,xIdx)%>">
        <input type="hidden" name="hidDenpyoData" value="<%=apstrDenpyoTbl(COL_DENPYONO,xIdx)%>">
        <input type="hidden" name="hidKakuteiData" value="<%=apstrDenpyoTbl(COL_KAKUTEIFLG,xIdx)%>">
	
	</tr>
<%next%>
	
	</table>
	</td></tr>
		
	</td></tr>
	</table></td></tr></table>
　　
　　<!--ページ遷移用フォーム-->
		<input type="hidden" name="hidKensakuHoukou" value="<%=apintKensakuHoukou%>">
		<input type="hidden" name="hidRcdNumber"  value="<%=apintRcdNum%>">
		<input type="hidden" name="hidHyoujiKensu"value="<%=apintHyoujiKensu%>">
		<input type="hidden" name="hidTenpoKbn"   value="<%=request("hidTenpoKbn")%>">
		<input type="hidden" name="selTenpo"      value="<%=request("selTenpo")%>">
		<input type="hidden" name="txtKounyuSaki" value="<%=request("txtKounyuSaki")%>">
		<input type="hidden" name="txtDenpyoFr"   value="<%=request("txtDenpyoFr")%>">
		<input type="hidden" name="txtDenpyoTo"   value="<%=request("txtDenpyoTo")%>">
		<input type="hidden" name="selDateFrY"    value="<%=request("selDateFrY")%>">
		<input type="hidden" name="selDateFrM"    value="<%=request("selDateFrM")%>">
		<input type="hidden" name="selDateFrD"    value="<%=request("selDateFrD")%>">
		<input type="hidden" name="selDateToY"    value="<%=request("selDateToY")%>">
		<input type="hidden" name="selDateToM"    value="<%=request("selDateToM")%>">
		<input type="hidden" name="selDateToD"    value="<%=request("selDateToD")%>">
		<input type="hidden" name="rdoKakunin"    value="<%=request("rdoKakunin")%>">
		<input type="hidden" name="hidUpdFlg">
	
	</form>
	</body>
	</html>

	
<%'JAVA SCRIPT%>

<script language="javascript">
<!--	

//ｳｲﾝﾄﾞｳの制御 & 項目の送信
function asOpenWin(xTenpoCd,xTenpoNm,xDenpNo,xDate,xKounyusaki,xKingaku,xFlg,xKakuteiFlg)
{
    xWin ="?hidShinki=1&hidTenpoCd=" + xTenpoCd + "&hidTenpoNm=" + xTenpoNm +
		  "&hidTenpoKbn=" + <%=request("hidTenpoKbn")%> + "&hidDenpyoNo=" + xDenpNo + "&hidDate=" + xDate + "&hidKounyusaki=" + xKounyusaki + 
          "&hidKingaku=" + xKingaku + "&hidShimeFlg=" + xFlg + "&hidZandaka=" + <%="'" & apintZandaka & "'"%> + "&hidKakuteiFlg=" + xKakuteiFlg 
	parent.fraCommand.asWindowOpen(xWin)
}

//ページ遷移
function asjMovePage(xNum,vFlg)
{
	//前のデータ→2　次のデータ→1
	frmNextPage.hidKensakuHoukou.value=vFlg;
	frmNextPage.hidRcdNumber.value=xNum;
	frmNextPage.submit();
}

//確定チェックボックス(データ数複数行/1行)
<%if ubound(apstrDenpyoTbl,2) <> 0 then%>	
	function asjSetKakuteiData(xIdx)
	{
	    if (frmNextPage.chkKakunin[xIdx].checked==true){
			frmNextPage.hidKakuteiData[xIdx].value="1";
	    }else{
			frmNextPage.hidKakuteiData[xIdx].value="0"; 
	    }
	}
<%else%>
	function asjSetKakuteiData(xIdx)
	{
	    if (frmNextPage.chkKakunin.checked==true){
			frmNextPage.hidKakuteiData.value="1";
	    }else{
			frmNextPage.hidKakuteiData.value="0"; 
	    }
	}
<%end if%>

//-->
</script>

<%	
end sub
%>

<%
Sub asMsgHTML(apErrMsg)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  　　　　　: 2008/11/12 Ver 8.11.13 確定フラグ追加による修正 by 北原
'************************************************************************

	'HTML作成
%>
	<body onload="parent.fraList.frmListCommand.submit();">

	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="80%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong><%=apErrMsg%><strong></font></td>
	</tr>
	</table>
	</center>
    
	</body>
	</html>
<%
end sub
%>