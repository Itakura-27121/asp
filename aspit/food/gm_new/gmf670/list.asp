<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 従業員一覧
'*  備考        :
'*  更新履歴    : 2001/11/29 Ver 001 版数を001とする  by 山村
'*              : 2009/12/16 Rev 9.12.16 エラーログの追加 by Seike
'*              : Rev 11.9.6 管理区分2,3追加対応(M_社員⇒VM_社員を見る) by 池松
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


//-->
</script>
</head>

<%
	'変数宣言
	Dim aglngKigyoCd			'企業CD(ﾛｸﾞｲﾝ企業)
	Dim agstrSearchData()		'検索データ収納配列
	Dim aglngSearchCnt			'検索データ件数
	Dim agintResultFlg			'検索結果
	Dim aglngRcdNum				'レコード位置
	Dim agintKensakuHoukou		'検索方向
	Dim agintPhase				'ｺﾏﾝﾄﾞﾌｪｰｽﾞ	
	
	Dim agselTenpo				'選択店舗
	Dim agselKanriKbn			'選択管理区分
	Dim agintSyonin				'本部承認
	Dim agintHyoujiCnt			'表示件数
	Dim agintTaisyaKbn			'退職者区分
	Dim agintJugyoin			'従業員区分
	Dim agintSyainFrom			'従業員From
	Dim agintSyainTo			'従業員To	
	Dim agstrWhere				'検索条件
	
	'メイン
	call Main


Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'変数セット
	if Request("selKigyoR")="" then
		aglngKigyoCd = Session("Wk_ComCD")				'ﾛｸﾞｲﾝ企業
	else
		aglngKigyoCd = Request("selKigyoR")				'FCｻﾞｰ
	end if
	agselTenpo = Request("selTenpoList")				'選択店舗
	agintHyoujiCnt = Request("selHyoujiKensuList")		'表示件数
	agintTaisyaKbn = Request("rdoTaisya")				'退職者区分
	agintJugyoin = Request("rdoJugyoin")				'従業員区分
	if Request("txtFrom") = "" then						'社員From
		agintSyainFrom = 0
	else
		agintSyainFrom = Request("txtFrom")
	end if
	if Request("txtTo") = "" then						'社員To
		agintSyainTo = 99999999
	else
		agintSyainTo = Request("txtTo")
	end if
	aglngRcdNum = Request("hidRcdNumber")				'検索開始位置
	if aglngRcdNum = "" then aglngRcdNum = 0
	agintKensakuHoukou = Request("hidKensakuHoukou")	'検索方向	
	if agintKensakuHoukou = "" then agintKensakuHoukou = 0
	
	if Request("radSyonin")="" then						'本部承認
		agintSyonin=2	
	else
		agintSyonin=Request("radSyonin")
	end if

	if Request("selKanriKbn")="NOSELECT" then			'管理区分
		agselKanriKbn=0	
	else
		agselKanriKbn=Request("selKanriKbn")
	end if
	
	select case Request("DownLoadFlg")
	case "1"
	'ﾀﾞｳﾝﾛｰﾄﾞ
		call asSetWhere
		if not(afGetField()) then exit sub
		exit sub
	case "2"
		call asUpLoad
		exit sub
	case "9"
	case else
		call asSetWhere
		call asGetData		
	end select

	
end sub
%>


<%
Sub asUpLoad()
'************************************************************************
'*  関数名　　: asUpLoad() 
'*  版数　　　: 001
'*  機能概要　: ｱｯﾌﾟﾛｰﾄﾞ用HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/30 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
Dim apstrDir
Dim apTempDir	

	apTempDir = cfSetDatetime()
	apTempDir = left(apTempDir,4) & Mid(apTempDir,6,2) & Mid(apTempDir,9,2) & Mid(apTempDir,12,2) & Mid(apTempDir,15,2) & right(apTempDir,2)

	'データベース接続
	if not(cfConnectDatabase) then 
		call asDisplayMsg(99)
		'□■　エラーログ追加　■□
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(search.asp)" & err.Description, "Error","gmf670")
		exit sub
	end if
	
	xStr = "SELECT ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
	objRS.Open xStr,objConn,3,3
	
	if objRS.EOF or objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")="" or isnull(objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")) then
		call asDisplayMsg(3)
		'□■　エラーログ追加　■□
		call csOutputLogTxt(err.number, "ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽの所得に失敗(search.asp)" & err.Description, "Error","gmf670")
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		Session("UploadFileSavePath") = objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")
	end if

	'データベース接続解除
	call cfCloseDatabase
	
	'アップロードファイル名指定
	Session("UploadFileName") = "jugyoin"
	
%>
<script language="JavaScript">
//送信ﾌｧｲﾙﾁｪｯｸ
function aschkFileNM(){
	var apFile = document.frmUpLoad.uploadFile1.value;
	var apFileLen = apFile.length;
    var apPathLen = apFile.length - 12;
    var apFileNm = apFile.substring(apPathLen,apFileLen);
    
	if (apFile == ""){
	   alert("ファイル名を入力してください！");
	   return;}
	if (apFileNm != '\\jugyoin.csv'){
	   alert("ファイル名が<jugyoin.csv>ではありません！");}
	else{
	   document.frmUpLoad.submit();}
	return;
}
//-->
</script>

<body onload="frmCommand.submit();">
	<table border="0" width="100%" height="100%">
	<form enctype="multipart/form-data" method="post" id="idUpLoad" name="frmUpLoad" action="../../common/upload.asp">
	 
	<tr><td align="center" valign="center">
		<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px" nowrap>
				<font color="white">送信ファイル</font></td>
			<td colspan="3" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="file" name="uploadFile1" style="width:300"></td></tr></table>
			<br>
			<input type="button" value="送　信" style="HEIGHT: 25px; WIDTH: 80px" id="submit1" name="submit1" onclick="aschkFileNM();">
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 80px" id="reset1" name="resInput"></td>
		</center>
	</form>
	<form action="command.asp?hidCommandPhase=0" method="post" name="frmCommand" target="fraCommand"></form>
	</td></table>
	</body>
</html>
<%
end sub
%>

<%
sub asSetWhere()
'************************************************************************
'*  関数名　　: asSetWhere() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/30 Ver 001 版数を001とする  by 山村
'*			　: Rev 11.9.6 管理区分2,3追加対応(M_社員⇒VM_社員を見る) by 池松
'************************************************************************

	'WHERE文作成
	agstrWhere = "VM_社員.企業CD = " & aglngKigyoCd & " " & _
				 "AND 社員CD BETWEEN " & agintSyainFrom & " AND " & agintSyainTo & " "
	select case agselTenpo
	case "NOSELECT"
		if Request("selKigyoR")<>"" then
			agstrWhere = agstrWhere & " AND (VM_社員.店舗CD IN " 
			agstrWhere = agstrWhere & " (SELECT 店舗CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD") & " AND 企業CD=" & aglngKigyoCd & ")"
			agstrWhere = agstrWhere & " or VM_社員.新店舗CD IN "
			agstrWhere = agstrWhere & " (SELECT 店舗CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD") & " AND 企業CD=" & aglngKigyoCd & "))"
		end if
	case else
		agstrWhere = agstrWhere & "AND (VM_社員.店舗CD = " & agselTenpo & " or VM_社員.新店舗CD = " & agselTenpo & ") " 
	end select

	select case cint(agintJugyoin)
	case 0
		agstrWhere = agstrWhere & " AND 社員区分 = 0" 
	case 1
		agstrWhere = agstrWhere & " AND 社員区分 <> 0" 
	case else
	end select

	if cinT(agintTaisyaKbn) = 1 then
		agstrWhere = agstrWhere & " AND 退社年月日 >='" & Format(now,"yyyy/mm/dd") & "'"
	end if
	
	if cint(agselKanriKbn)<>0 then
		agstrWhere = agstrWhere & " AND 管理区分=" & agselKanriKbn
	end if

	if cint(agintSyonin)<>2 then
		agstrWhere = agstrWhere & " AND 本部承認区分=" & agintSyonin
	end if
	
end sub
%>

<%
sub asGetData()
'************************************************************************
'*  関数名　　: asGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/08 Ver 001 版数を001とする  by 山村
'*			　: Rev 11.9.6 管理区分2,3追加対応(M_社員⇒VM_社員を見る) by 池松
'************************************************************************

	
	xStr = "SELECT 社員CD,氏名,CASE WHEN 社員区分=0 THEN '社' ELSE CASE WHEN 社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END ," & _
		   "店舗.店舗名称,部署.部署名称,新店舗開始日,新店舗.店舗名称,新部署.部署名称, " & _
	       "(CASE WHEN 社員区分=0 THEN 0 ELSE CASE WHEN 新店舗開始日 >'" & format(now,"yyyy/mm/dd") & "' THEN VM_社員.店舗CD ELSE VM_社員.新店舗CD END END) オーダー " & _
	       "FROM VM_社員 LEFT JOIN M_店舗 AS 店舗 ON 店舗.企業CD = VM_社員.企業CD AND 店舗.店舗CD = VM_社員.店舗CD " & _
	       "LEFT JOIN M_店舗 AS 新店舗 ON 新店舗.企業CD = VM_社員.企業CD AND 新店舗.店舗CD = VM_社員.新店舗CD " & _
	       "LEFT JOIN M_部署 AS 部署 ON 部署.企業CD = VM_社員.企業CD AND 部署.部署CD = VM_社員.部署CD " & _
	       "LEFT JOIN M_部署 AS 新部署 ON 新部署.企業CD = VM_社員.企業CD AND 新部署.部署CD = VM_社員.新部署CD " & _
	       "WHERE " & agstrWhere & " " & _
	       "ORDER BY オーダー,社員CD"
	
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xStr,agintKensakuHoukou,agintHyoujiCnt,aglngRcdNum,aglngSearchCnt,agstrSearchData,True)
	
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL	
		call asDisplayMsg(1)		'データ無し処理
	case SQL_NG			
		call asDisplayMsg(99)		'DBエラー時の処理
		'□■　エラーログ追加　■□
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf670")
	case else			
		call asEditHTML				'HTML文作成
	end select

%>
</body>
</html>
<%	
end sub	
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : asEditHTML() 
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/05/08 Ver 001 版数を001とする  by 山村
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用

	agintPhase = 2
%>
<body onload="frmCommand.submit();">
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn = ""
		apblnBackBtn = "<input type=button value='前のデータ' name=btnBack onclick='frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();' style='HEIGHT: 22px; WIDTH: 70px'>"
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn = "<input type=button value='次のデータ' name=btnNext onclick='frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();' style='HEIGHT: 22px; WIDTH: 70px'>"
		apblnBackBtn = "<input type=button value='前のデータ' name=btnBack onclick='frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();' style='HEIGHT: 22px; WIDTH: 70px'>"
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn = "<input type=button value='次のデータ' name=btnNext onclick='frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();' style='HEIGHT: 22px; WIDTH: 70px'>"
		apblnBackBtn = ""
	end select
	
	%>
	<center>
	<table width="778px" border="0" height="100%">
	<tr height="46px"><td>
	<div id="Layer_Top" style="position:absolute; width:778px; height:100%; z-index:1;top: 5px;">
	<table WIDTH="750px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<td NOWRAP align="right" height="20px" valign="middle" width="25%">
			<%=apblnBackBtn%></td>
			<td width="50%" align="center">
			<table WIDTH="280px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2">
			<tr>
				<td width="100%" height="20px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aglngSearchCnt %></strong></font>
				<font color="white">件（<% = aglngRcdNum/agintHyoujiCnt+1%> / <% = (aglngSearchCnt+agintHyoujiCnt-1)\agintHyoujiCnt %>ページ）</font></td></tr></table></td>
			<td NOWRAP align="left" height="20px" valign="middle" width="25%">
			<%=apblnNextBtn%></td></tr>
	</table>
	<table width="750px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
		 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
	<!--ﾍｯﾀﾞｰ部-->
	<tr height="20px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td width="10%"><font color="white">コード</font></td>
		<td width="17%"><font color="white">氏名</font></td>
		<td width="4%"><font color="white">区分</font></td>
		<td width="11%"><font color="white">新店開始日</font></td>
		<td width="19%"><font color="white">店舗</font></td>
		<td width="10%"><font color="white">部署</font></td>
		<td width="19%"><font color="white">新店舗</font></td>
		<td width="10%"><font color="white">新部署</font>
		<form action="command.asp?hidCommandPhase=1" method="post" name="frmCommand" target="fraCommand"></form>
		<form action="list.asp" method="post" name="frmChgPage" target="fraList">
			<input type="hidden" name="hidKousinFlg" value=1>
			<input type="hidden" name="hidKensakuHoukou">
			<input type="hidden" name="selTenpoList" value=<% = agselTenpo %>>
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiCnt %>>
			<input type="hidden" name="rdoJugyoin" value=<% = agintJugyoin %>>
			<input type="hidden" name="rdoTaisya" value=<% = agintTaisyaKbn %>>
			<input type="hidden" name="txtFrom" value=<% = agintSyainFrom %>>
			<input type="hidden" name="txtTo" value=<% = agintSyainTo %>>
			<input type="hidden" name="selKanriKbn" value=<% = agselKanriKbn %>>
			<input type="hidden" name="radSyonin" value=<% = agintSyonin %>>
			<input type="hidden" name="selKigyoR" value=<% = Request("selKigyoR") %>>
			<input type="hidden" name="DownLoadFlg">
			<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>></form></td>
	</tr></table></div>
<%	
	'結果表示	
	call asListHTML_Main
		%>
<%
end sub
%>

<%
Sub asListHTML_Main()
'************************************************************************
'*  関数名　　: asListHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/08 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim aplngIdx	'ループカウンタ
Dim apstrHTML	'確認部HTML
Dim apstrColor	'bgcolor


	%>
	<!--明細-->
	<div id="Layer_Bottom" style="position:absolute; width:100%; height:82%; overflow: auto;z-index:1; top: 52px;">
	<table width="750px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
		 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
	<%
	aplngIdx = 0
	Do until aplngIdx > ubound(agstrSearchData,2)
%>	
	<tr height="20px" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<td width="10%" align="right"><% =agstrSearchData(0,aplngIdx)%></font></td>
		<td width="17%">&nbsp;<% =agstrSearchData(1,aplngIdx)%></font></td>
		<td width="4%" align="center" ><% =agstrSearchData(2,aplngIdx)%></font></td>
		<td width="11%">&nbsp;<% =asResetDate(agstrSearchData(5,aplngIdx))%></font></td>
		<td width="19%">&nbsp;<% =agstrSearchData(3,aplngIdx)%></font></td>
		<td width="10%">&nbsp;<% =agstrSearchData(4,aplngIdx)%></font></td>
		<td width="19%">&nbsp;<% =agstrSearchData(6,aplngIdx)%></font></td>
		<td width="10%">&nbsp;<% =agstrSearchData(7,aplngIdx)%></font></td>
	</tr>
<%		
		aplngIdx = aplngIdx + 1
	Loop
	%>
	</table></div></td></tr></table>
	<%
end sub
%>

<%
function asResetDate(apstrDate)
'************************************************************************
'*  関数名　　: asResetDate 
'*  版数　　　: 001
'*  機能概要　: 日付の再セット(9999/99/99)は削除
'*  引数　　　: apstrDate 日付
'*  戻り値　　: 無し
'*  備考　　　: 9999/99/99の非表示対策
'*  更新履歴　: 2001/11/30 Ver 001 版数を001とする  by 山村
'************************************************************************
	if apstrDate="9999/99/99" then
		asResetDate = ""
	else
		asResetDate = apstrDate
	end if
end function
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
'*  更新履歴　: 2001/11/30 Ver 001 版数を001とする  by 山村
'*			　: Rev 11.9.6 管理区分2,3追加対応(M_社員⇒VM_社員を見る) by 池松
'************************************************************************
Dim apstrResultFlg
Dim aplngCnt
Dim apstrField()
Dim apstrDowloadKey
Dim apIdx
	
	afGetField = false		'戻り値初期化
		
	'ﾌｨｰﾙﾄﾞ名取得
	xStr = "SELECT dbo.syscolumns.name,dbo.syscolumns.colorder " & _
		   "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " & _
		   "dbo.sysobjects.id=dbo.syscolumns.id " & _
		   "WHERE dbo.sysobjects.name= 'VM_社員' " & _
		   "ORDER BY dbo.syscolumns.colorder"

	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,aplngCnt,apstrField,true)
	
	select case agintResultFlg
	case SQL_NG
		call asDisplayMsg(99)
		'□■　エラーログ追加　■□
		call csOutputLogTxt(err.number, "afGetField(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf670")
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(2)
	case else
		apstrDowloadKey=""
		for apIdx=0 to ubound(apstrField,2)
			select case apstrField(0,apIdx)
			'ダウンロードしない項目
			case "ID番号","出勤区分0","出勤区分1","出勤区分2","出勤区分3","出勤区分4","出勤区分5","出勤区分6","出勤区分7","月給","新月給","備考","ﾕｰｻﾞID","更新日付"
			'ダウンロード項目の設定
			case else
				if cint(apIdx)=0 then
					apstrDowloadKey = apstrField(1,apIdx)
				else
					apstrDowloadKey = apstrDowloadKey & "," & apstrField(1,apIdx)
				end if
			end select
		next
		'ダウンロード
		agstrWhere = " WHERE 企業CD= " & aglngKigyocd & " AND " & agstrWhere
		select case cfDownLoadSQL2("VM_社員",apstrDowloadKey,Null,agstrWhere,"jugyoin",true)
		case SQL_NG	'ﾃﾞｰﾀ取得失敗
			call asDisplayMsg(99)
			'□■　エラーログ追加　■□
			call csOutputLogTxt(err.number, "afGetField(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gmf670")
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
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/30 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg
Dim apintIdx

	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください"
	case 3
		apstrMsg = "コントロールマスタが正しく設定されていません"
	case 9
		apstrMsg = "ダウンロードが終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
<body onload="frmCommand.submit();">
	<table width="100%" height="100%">
	<form action="command.asp?hidCommandPhase=0" method="post" name="frmCommand" target="fraCommand"></form>
	<tr><td align="center" valign="center">
		<strong><font color="red"><%=apstrMsg%></font></strong></td></tr>
	</table>
</body>
</html>
<%
	
end sub
%>

