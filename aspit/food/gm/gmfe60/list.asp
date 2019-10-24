<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--

//検索ボタンクリック時
function asjOnKensakuClk(){
	//従業員別
	if (frmSearch.rdoHyoujiKbn[0].checked == true) {
		if(afjChkKensaku()){
			frmSearch.hidDispPhase.value='1';
			asjSetCookie();
			frmSearch.action = "list.asp"
			frmSearch.target = "fraList"
			frmSearch.submit();
		}
	}else{
	//担当業務別
		if(afjChkKensaku()){
			if (frmSearch.selTenpo.value == "NOSELECT"){
				alert("表示区分「担当業務」にて検索される場合は \n「店舗名」を必ず選択してください")
				frmSearch.selTenpo.focus();
				return false;
			}
			if (frmSearch.selGyoumu.value == "NOSELECT"){
				alert("表示区分「担当業務」にて検索される場合は \n「担当業務」を必ず選択してください")
				frmSearch.selGyoumu.focus();
				return false;
			}
			frmSearch.hidPhase.value='2';
			asjSetCookie();
			frmSearch.hidGyomuNm.value = frmSearch.selGyoumu[frmSearch.selGyoumu.selectedIndex].text;
			frmSearch.action = "meisai.asp"
			frmSearch.target = "fraMeisai"
			frmSearch.submit();
		}
	}
}
	<% csFuncIsNumeric2 %>
	<% call csFuncToHankaku() %>
	
//社員CD妥当性チェック
function afjChkKensaku(){
	//from
	<% csMinusChk "document.frmSearch.txtSyainCdFr" %>	
	if (csFuncToHankaku(frmSearch.txtSyainCdFr)==false){return false;}
	if (csFuncIsNumeric2(frmSearch.txtSyainCdFr,8,0)==false){return false;}
	//to
	<% csMinusChk "document.frmSearch.txtSyainCdTo" %>	
	if (csFuncToHankaku(frmSearch.txtSyainCdTo)==false){return false;}
	if (csFuncIsNumeric2(document.frmSearch.txtSyainCdTo,8,0)==false){return false;}
	//from<to
	if ((parseInt(frmSearch.txtSyainCdFr.value) > parseInt(frmSearch.txtSyainCdTo.value)) && 
		(frmSearch.txtSyainCdTo.value != "")){
		alert("ﾒﾆｭｰCDの範囲指定が誤っています");return false;}
	return true;
}

//社員CDor社員名クリック時
function asSyainClk(xSyainCd,xSyainNm){
	frmMeisai.hidPhase.value = "0";
	frmMeisai.hidSyainCd.value = xSyainCd;
	frmMeisai.hidSyainNm.value = xSyainNm;
	frmMeisai.submit();
}

//クッキー保存値取得
function asjGetCookie(){
	var xKensu = csGetCookie("HyoujiKensu");
	if (xKensu == ""){
		xKensu = 10;
	}
	frmSearch.selHyoujiKensu.value = xKensu;
	
	var xKubun = csGetCookie("HyoujiKubun");
	if (xKubun == ""){
		xKubun = 0;
	}
	frmSearch.rdoHyoujiKbn[xKubun].checked = true;
	frmSearch.hidHyoujiKbn.value = xKubun;
	
	var xSettei = csGetCookie("GyomuSettei");
	if (xSettei == ""){
		xSettei = 0;
	}
	frmSearch.rdoSettei[xSettei].checked = true;
	frmSearch.hidSettei.value = xSettei	
}
//クッキー保存
function asjSetCookie(){
	csSetCookie("HyoujiKensu",frmSearch.selHyoujiKensu.value)
	csSetCookie("HyoujiKubun",frmSearch.hidHyoujiKbn.value)	
	csSetCookie("GyomuSettei",frmSearch.hidSettei.value)	
}
history.forward();	//ブラウザの戻るボタンを無効化
//-->
</script>
</head>

<%
	call csSetCookie
	call csGetCookie

	Dim agintKigyoCd		'企業CD
	Dim agintTenpoCd		'店舗CD
	Dim agintTenpoKbn		'店舗区分

	Dim agintTenpoCnt		'店舗抽出 件数
	Dim agstrTenpoTbl()		'店舗抽出 テーブル

	Dim agintGyoumuCnt		'担当業務抽出 件数
	Dim agstrGyoumuTbl()	'担当業務抽出 テーブル	
		
	Dim aglngFrom			'検索範囲From
	Dim aglngTo				'検索範囲To
	
	Dim agintTantoCnt		'リスト表示用データ 件数
	Dim agstrTantoTbl()		'リスト表示用データ テーブル
	Dim agstrSyainTbl()		'リスト表示用データ テーブル
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim agintHyoujiKensu	'表示件数

	Dim agstrSysDateTime	'システム日付

	'INDEX
	Const COL_SYAINCD = 0
	Const COL_SYAINNM = 1
	Const COL_TENPOCD = 2
	Const COL_TENPONM = 3
	Const COL_GYOMUCD = 4
	Const COL_GYOMUNM = 5
		
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub

	agintKigyoCd = Session("wk_ComCD")  '企業CD
	agintTenpoCd = Session("wk_BrcCD")	'店舗CD
	
	agstrSysDateTime = cfSetDatetime

'検索画面表示
	if request("hidDispPhase") = "0" then
		'店舗CD検索
		if not afGetTenpo() then exit sub
		'担当業務検索
		if not afGetGyoumu() then exit sub
		'初期検索画面表示
		call asKensakuHtml

'検索結果リスト表示
	else
		if request("rdoHyoujiKbn") <> "1" then
			'リスト表示用データ抽出
			if not afGetData() then exit sub
			'検索結果HTML作成
			call asListHTML
		end if
		
	end if
	
end sub
%>
<%	
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 対象店舗抽出
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************	
Dim xSql

	afGetTenpo = false

'ログイン店舗の店舗区分取得（0:店舗 1:本部 2:配送部門）
	xSql = "SELECT 店舗区分 FROM M_店舗" 
	xSql = xSql & " WHERE 店舗CD = " & agintTenpoCd 
	xSql = xSql & " and 企業CD = " & agintKigyoCd 
 
	Select Case cfGetSearchData(xSql,agintTenpoKbn,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetTenpo(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gare60")
		asGotoErr(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		asGotoErr(1)
		exit function
	case SQL_SUCCESS
	end select
	
'本部ログインの場合、対象店舗CD抽出
	if Ccur(agintTenpoKbn) <> 0 then

		xSql = "select 店舗CD, 店舗名称 from M_店舗 "
		xSql = xSql & " where 企業CD = " & agintKigyoCd

		select case cfMkArraySearchData(xSql,agintTenpoCnt,agstrTenpoTbl,True)
		case SQL_NG
		'ｴﾗｰ
			call csOutputLogTxt(err.number, "afGetTenpo(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gare60")
			asGotoErr(SQL_NG)
			exit function
		case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			asGotoErr(1)
			exit function
		case SQL_SUCCESS
		end select
		
	end if
	
	afGetTenpo = true
	
end function
%>
<%	
function afGetGyoumu()
'************************************************************************
'*  関数名　　: function afGetGyoumu() 
'*  版数　　　: 001
'*  機能概要　: 担当業務抽出
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************	
Dim xSql

	afGetGyoumu = false

	xSql = "select 業務CD, 業務名称 from M_担当業務 "
	xSql = xSql & " where 企業CD = " & agintKigyoCd

	select case cfMkArraySearchData(xSql,agintGyoumuCnt,agstrGyoumuTbl,True)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetGyoumu(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gare60")
		asGotoErr(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		asGotoErr(2)
		exit function
	case SQL_SUCCESS
	end select
		
	afGetGyoumu = true
	
end function
%>

<%	
Sub asKensakuHtml()
'************************************************************************
'*  関数名　　: Sub asKensakuHtml() 
'*  版数　　　: 001
'*  機能概要　: 検索画面 HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************	
Dim xIdx
%>
<body>
<form action="list.asp" method="post" name="frmSearch" target="fraList">
<table width="300px" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align="center" >
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td align="center" colspan="2"><font color="white">検索条件</font></td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width=70px>
			<font color="white">表示件数</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size=1 name="selHyoujiKensu" style="width:45px">
			<%for xIdx=5 to 25 step 5%>
				<% if xIdx=15 then  %>
					<option value="<%=xIdx%>" selected ><%=xIdx%></option>
				<%else %>
					<option value="<%=xIdx%>"><%=xIdx%></option>
				<%end if%>
			<%next%>
			</select>件</td>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width=70px>
			<font color="white">従業員CD</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtSyainCdFr"style="width:70px" maxlength=8  align="left">
			&nbsp;～&nbsp;
			<input type="text" name="txtSyainCdTo"style="width:70px" maxlength=8  align="left">
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width=70px>
			<font color="white">氏名</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">
			＊&nbsp;<input type="text" name="txtSyainNm"style="width:80%">&nbsp;＊
		</td>
	</tr>
	<%'本部ﾛｸﾞｲﾝ時のみ店舗リスト表示 
	 if Cint(agintTenpoKbn) <> 0 then %>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width=70px>
				<font color="white">店舗名</font>
			</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selTenpo" style="width:100%">
					<%Call csMakeList(agstrTenpoTbl, 0, 1, 0, true, agintTenpoCnt) %>
				</select>
			</td>		
		</tr>
		<tr>
	<%else%>
		<input type="hidden" name="selTenpo" value="<%=agintTenpoCd%>">
	<%end if%>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width=70px>
			<font color="white">担当業務</font>
		</td>	
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select name="selGyoumu" style="width:100%" >
				<%Call csMakeList(agstrGyoumuTbl, 0, 1, 0, true, agintGyoumuCnt) %>
			</select>
		</td>		
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width=70px>
			<font color="white">表示区分</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="rdoHyoujiKbn" value="0" onclick="hidHyoujiKbn.value='0';"checked>従業員
			<input type="radio" name="rdoHyoujiKbn" value="1" onclick="hidHyoujiKbn.value='1';">担当業務
			<input type="hidden" name="hidHyoujiKbn">
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width=70px>
			<font color="white">業務設定</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="rdoSettei" value="0"onclick="hidSettei.value='0';" checked>全員
			<input type="radio" name="rdoSettei" value="1" onclick="hidSettei.value='1';">設定有
			<input type="radio" name="rdoSettei" value="2" onclick="hidSettei.value='2';">設定無
			<input type="hidden" name="hidSettei">
		</td>	
	</tr>
</table>
<table width="300px" height="50px"align="center">
	<tr>
		<td width="50%" align="center">
			<input type="button" name"btnKensaku" value="検索" style="width:80px;"
			 onclick="asjOnKensakuClk();">
		</td>
		<td width="50%" align="center">
			<input type="button" name="btnReset" value="クリア"style="width:80px;"onclick="reset();asjGetCookie();">
		</td>
	</tr>
</table>
	<input type="hidden" name="hidDispPhase">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidKigyoCd" value="<%=agintKigyoCd%>">
	<input type="hidden" name="hidGyomuNm" >
</form>
<script Language="JavaScript">
<!--
asjGetCookie();
</script>
	
<%end sub%>
<%	
function afGetData()
'************************************************************************
'*  関数名　　: Sub afGetData() 
'*  版数　　　: 001
'*  機能概要　: リスト表示用データ抽出
'*  引数　　　: 無し
'*  戻り値　　: true;成功 false;失敗
'*  備考　　　:
'*  更新履歴  : 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************	
Dim xSql
Dim xSyainFr
Dim xSyainTo
Dim xIdx

	afGetData = false

'表示件数
	agintHyoujiKensu = Request("selHyoujiKensu")

'社員CD設定
	if request("txtSyainCdFr") = "" then 
		xSyainFr = "0"
	else
		xSyainFr = request("txtSyainCdFr")
	end if
	if request("txtSyainCdTo") = "" then 
		xSyainTo = "99999999"
	else
		xSyainTo = request("txtSyainCdTo")
	end if
	
	'1回目;担当業務表示用データ 2回目;ページ切替用データ
	for xIdx = 0 to 1
 	
		xSql = "select wm_社員.社員CD"
		xSql = xSql & ", wm_社員.氏名"
		xSql = xSql & ", wm_社員.店舗CD" 
		xSql = xSql & ", wm_社員.店舗名称"
		if xIdx = 0 then
			xSql = xSql & ", M_担当業務設定.業務CD"
			xSql = xSql & ", M_担当業務.業務名称"
		end if
	'FROM
		xSql = xSql & " from "
		xSql = xSql & "( select M_社員.企業CD"
		xSql = xSql & ", M_社員.社員CD"
		xSql = xSql & ", M_社員.社員区分"
		xSql = xSql & ", M_社員.氏名" 
		xSql = xSql & ", M_社員.退社年月日"
		xSql = xSql & ", M_社員.店舗CD"
		xSql = xSql & ", M_店舗.店舗名称"
		xSql = xSql & "  from M_社員"
		xSql = xSql & "  left join M_店舗"
		xSql = xSql & "    on  M_社員.企業CD = M_店舗.企業CD "
		xSql = xSql & "    and M_社員.店舗CD = M_店舗.店舗CD " 
		xSql = xSql & "  where M_社員.新店舗開始日 > '" & left(agstrSysDateTime,10) & "'" 
		xSql = xSql & " union " 
		xSql = xSql & "  select M_社員.企業CD"
		xSql = xSql & ", M_社員.社員CD"
		xSql = xSql & ", M_社員.社員区分"
		xSql = xSql & ", M_社員.氏名"
		xSql = xSql & ", M_社員.退社年月日"
		xSql = xSql & ", M_社員.新店舗CD"
		xSql = xSql & ", M_店舗.店舗名称"
		xSql = xSql & "  from M_社員"
		xSql = xSql & "  left join M_店舗"
		xSql = xSql & "    on  M_社員.企業CD   = M_店舗.企業CD"
		xSql = xSql & "    and M_社員.新店舗CD = M_店舗.店舗CD"
		xSql = xSql & "  where M_社員.新店舗CD <> 0"
		xSql = xSql & ") as wm_社員 "
	'JOIN
		if xIdx = 0 or request("selGyoumu") <> "NOSELECT" or request("rdoSettei") <> "0"  then
			xSql = xSql & " left join M_担当業務設定"
			xSql = xSql & "   on  wm_社員.企業CD = M_担当業務設定.企業CD"
			xSql = xSql & "   and wm_社員.社員CD = M_担当業務設定.従業員CD"
			xSql = xSql & " left join M_担当業務"
			xSql = xSql & "   on  M_担当業務.企業CD = M_担当業務設定.企業CD"
			xSql = xSql & "   and M_担当業務.業務CD = M_担当業務設定.業務CD"
		end if
	'WHERE
		xSql = xSql & " where wm_社員.企業CD = " & agintKigyoCd
		xSql = xSql & "  and wm_社員.退社年月日 >= '" & left(agstrSysDateTime,10) & "'"
		'社員CD
		xSql = xSql & "  and wm_社員.社員CD between " & xSyainFr & " and " & xSyainTo 
		'社員氏名
		xSql = xSql & "   and wm_社員.氏名 like '%" & request("txtSyainNm") & "%'"
		'店舗
		if request("selTenpo") <> "NOSELECT" then	
			xSql = xSql & " and wm_社員.店舗CD =" & request("selTenpo")
		end if
		'担当業務・業務設定
		if request("selGyoumu") = "NOSELECT" then
			select case request("rdoSettei")
			case "0"
			case "1"
				xSql = xSql & " and M_担当業務設定.業務CD is not null "
			case "2"
				xSql = xSql & " and M_担当業務設定.業務CD is null "
			end select
		else
			select case request("rdoSettei")
			case "0"
				xSql = xSql & " and M_担当業務設定.業務CD = " & request("selGyoumu")
			case "1"
				xSql = xSql & " and M_担当業務設定.業務CD = " & request("selGyoumu")
				xSql = xSql & " and M_担当業務設定.業務CD is not null "
			case "2"
				xSql = xSql & " and wm_社員.社員CD not in "
				xSql = xSql & " (select 従業員CD from M_担当業務設定 where 業務CD = " & request("selGyoumu") &")"
			end select
		end if
	'GROUP BY
		if xIdx = 1 then
			xSql = xSql & "group by wm_社員.社員CD"
			xSql = xSql & ", wm_社員.社員区分"
			xSql = xSql & ", wm_社員.氏名"
			xSql = xSql & ", wm_社員.店舗CD"
			xSql = xSql & ", wm_社員.店舗名称"
		end if
	'ORDER BY	
		xSql = xSql & " order by wm_社員.店舗CD, wm_社員.社員区分, wm_社員.社員CD"

	'SQL文実行
		if xIdx = 0 then 
		'担当業務表示用データ
			'検索開始レコード位置設定
			aglngRcdNum = Request("hidRcdNumber")
			'検索データの取得
			agstrResultFlg = cfMkArraySearchData(xSql,agintTantoCnt,agstrTantoTbl,True)
		else
		'ページ切替用データ
			agstrResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrSyainTbl,true)
		end if

		select case agstrResultFlg
			case SQL_DATA_NONE
				'データ無し処理
				'検索データ総数設定
				call asErrorHTML(2)
				exit function
			case SQL_DATA_DEL
				'他ユーザからのデータ削除時の処理
				'検索データ総数設定
				call asErrorHTML(3)
				exit function
			case SQL_NG
				'エラー
				call asErrorHTML(SQL_NG)
				call csOutputLogTxt(err.number, "afGetData(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gare60")
				exit function
		end select
		
	next
		
	afGetData = true
	
end function
%>

<%
Sub asListHTML()
'************************************************************************
'*  関数名　　: Sub asListHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<body>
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
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="前のデータ" name="btnBack" <%=apblnBackBtn%> onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="次のデータ" name="btnNext" <%=apblnNextBtn%> onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></td></tr>
		</table>
	<%
	end if
	
	'結果表示	
	call asKekkaTbl
	%>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensu" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtSyainCdFr" value="<% = Request("txtSyainCdFr") %>">
		<input type="hidden" name="txtSyainCdTo" value="<% = Request("txtSyainCdTo") %>">
		<input type="hidden" name="txtSyainNm" value="<% = Request("txtSyainNm") %>">
		<input type="hidden" name="selTenpo" value="<% = Request("selTenpo") %>">
		<input type="hidden" name="selGyoumu" value="<% = Request("selGyoumu") %>">
		<input type="hidden" name="rdoSettei" value="<% = Request("rdoSettei") %>">
	</form>
</body>
</html>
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
'*  更新履歴  : 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************
	Dim xOldTenpoCd
	Dim xTanto
	Dim xIdx
	Dim xTantoIdx
	
	Dim agstrDaiburuiCd

	Dim apstrData
%>
	<table width="300px"><tr><td>
	<table WIDTH="100%" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr ALIGN="center">
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aglngTotalData %></strong></font>
				<font color="white">
				件 (
				<select name="selPage" style="width:40px; text-align:right;" 
				 onchange="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.hidRcdNumber.value=<%=agintHyoujiKensu%> * (this.value - 2);frmChgPage.submit();">
			<% for xIdx = 1 to (aglngTotalData + CInt(agintHyoujiKensu) - 1) \ CInt(agintHyoujiKensu) %>
				<% if CInt(aglngRcdNum / CInt(agintHyoujiKensu) + 1) = CInt(xIdx) then %>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<% else %>
					<option value="<%=xIdx%>"><%=xIdx%></option>
				<% end if %>
			<% next %>
				</select>
				 / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
				</font>
			</td>
		</tr>
	</table>
	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="60px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">コード</font>
			</td>
			<td width="120px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">氏名</font>
			</td>
			<td width="120px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">担当業務</font>
			</td>
		</tr>

	<% xOldTenpoCd = 0 %>
	<% for xIdx=0 to ubound(agstrSyainTbl,2)%>
	<!--店舗名表示-->
		<%if ccur(xOldTenpoCd) <> ccur(agstrSyainTbl(COL_TENPOCD,xIdx)) then %>
			<tr>
				<td height="15px" colspan="3" bgcolor=#ffcc66>
					<%=agstrSyainTbl(COL_TENPONM,xIdx)%>
				</td>
			</tr>
			<% xOldTenpoCd = agstrSyainTbl(COL_TENPOCD,xIdx) %>
		<% end if %>
	<!--社員明細表示-->
		<tr>
			<td width="60px" nowrap height="15px" align="right" valign="top" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<a href="javascript:asSyainClk(<%=agstrSyainTbl(COL_SYAINCD,xIdx)%>,'<%= agstrSyainTbl(COL_SYAINNM,xIdx)%>');">
					<%=agstrSyainTbl(COL_SYAINCD,xIdx)%>
				</a>
			</td>
			<td width="120px" nowrap height="15px" align="left" valign="top" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<a href="javascript:asSyainClk(<%=agstrSyainTbl(COL_SYAINCD,xIdx)%>,'<%= agstrSyainTbl(COL_SYAINNM,xIdx)%>');">
					<%=agstrSyainTbl(COL_SYAINNM,xIdx)%>
				</a>
			</td>
		<%'担当業務抽出
		xTanto = ""
		for xTantoIdx = aglngRcdNum to ubound(agstrTantoTbl,2)
			if ccur(agstrSyainTbl(COL_SYAINCD,xIdx)) =ccur(agstrTantoTbl(COL_SYAINCD,xTantoIdx)) and _
				ccur(agstrSyainTbl(COL_TENPOCD,xIdx)) =ccur(agstrTantoTbl(COL_TENPOCD,xTantoIdx)) then
				if xTanto = "" then		
					xTanto = agstrTantoTbl(COL_GYOMUNM,xTantoIdx)
				else
					xTanto = xTanto & "<br>" & agstrTantoTbl(COL_GYOMUNM,xTantoIdx)
				end if
			end if
		next
		if isnull(xTanto) = true then 
			xTanto = "&nbsp;"
		end if
		%>
			<td width="120px" nowrap height="15px" align="left" valign="top" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%=xTanto%>
			</td>
		</tr>
	<% next %>
	</table>
	</td></tr></table>

	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai">
		<input type="hidden" name="hidPhase">
		<input type="hidden" name="hidKigyoCd" value="<%=agintKigyoCd%>">
		<input type="hidden" name="hidSyainCd">
		<input type="hidden" name="hidSyainNm">
		<input type="hidden" name="hidPageHoukou" value="0">
		<input type="hidden" name="hidRecNum" value="0">
	</form>

	<%
end sub
%>
<%
Sub asErrorHTML(apIdx)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************
	Dim xMsg

	Select Case apIdx
		Case "1"
			xMsg = "大分類マスタに登録がありません"
		Case "2"
			xMsg = "検索データはありませんでした"
		Case "3"
			xMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"	
		case else
			xMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	End Select
	'HTML作成
	%>
	<body>
		<form action="list.asp" method="post" name="frmBack" target="fraList">
		<table align="center" valign="middle" width=100%" height="50%">
		<tr align="center" height="30%"><td></td></tr>
		<tr align="center" valign="bottom"><td>
		<strong><font color="red"><%=xMsg%></font></strong>
		</td></tr>
		<tr align="center"><td>
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensu" value="<% = agintHyoujiKensu %>">
			<input type="hidden" name="hidDispPhase" value="0">
		</td></tr></table></form>
	</body>
	</html>
	<%
end sub
%>
<%
Sub asGotoErr(xErrCd)
'************************************************************************
'*  関数名      : Sub asGotoErr() 
'*  版数        : 001
'*  機能概要    : ｴﾗｰHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2007/09/07 Ver 7.9.7 新規作成 By 大庭
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = xErrCd %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>