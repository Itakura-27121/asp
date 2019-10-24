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
'*  関数名　　: serch.asp() 
'*  版数　　　: 001
'*  機能概要　: ｱｯﾌﾟﾛｰﾄﾞ用HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/12 Ver 001 版数を001とする  by 宮城
'*            : 2010/01/26 Rev 10.1.26 閉店店舗対応 by M.Iiduka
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
Dim agstrGyotai()
Dim agintGyotaiCnt
Dim agstrTenpo()
Dim agintTenpoCnt
Dim agstrSQL
Dim agintError
Dim apstrBaseDate               '閉店非表示基点日
	
	call main
	
sub main
	'HTML作成
	Dim apstrDir
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'データベース接続
	if not(cfConnectDatabase) then 
		call asDisplayMsg(4)
		exit sub
	end if
	
	xStr = "SELECT ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
	objRS.Open xStr,objConn,3,3
	
	if objRS.EOF or objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")="" or isnull(objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")) then
		call asDisplayMsg(3)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		Session("UploadFileSavePath") = objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")
	end if

	'データベース接続解除
	call cfCloseDatabase
	
	'アップロードファイル名指定
	Session("UploadFileName") = "tenpomenu"
	
	'業態データ取得
	if afGetGyotai = false then
		call asDisplayMsg(agintError)
		exit sub
	end if
	'店舗データ取得
	if afGetTenpo = false then
		call asDisplayMsg(agintError)
		exit sub
	end if
%>
<body>
	<form  method="post" id="idUpLoad" name="frmUpLoad" action="hed.asp" target="fraTenpo">
	<table border="0" width="100%" height="100%">
	<tr><td align="center" valign="center">
		<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="200px" nowrap align="center">
				<font color="white">業態選択</font>
			</td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="200px" nowrap align="center">
				<font color="white">店舗選択</font>
			</td>
		</tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="200px" nowrap>
				<select name="selGyotai" multiple=1 style="width: 200px">
					<%call csMakeList(agstrGyotai,0,1,null,false,agintGyotaiCnt)%>
				</select>
			</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="200px" nowrap>
				<select name="selTenpo" multiple=1 style="width: 200px">
					<%call csMakeList(agstrTenpo,0,1,null,false,agintTenpoCnt)%>
				</select>
			</td>
		</tr>
		</table>
		<input type="hidden" value="0" name="hidULDLFlg">
		<input type="hidden" value=<%=apstrBaseDate%> name="hidBaseDate">
		<input type="button" value="全業態選択" style="HEIGHT: 25px; WIDTH: 80px" name="allgyotai" onclick="jfChkAll(0);">
		<input type="button" value="全店舗選択" style="HEIGHT: 25px; WIDTH: 80px" name="alltenpo" onclick="jfChkAll(1);">
		<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 80px" id="reset1" name="resInput">
	</td></tr>
	</table>
	</form>
	<script language="javascript">
	<!--
		function jfChkAll(xFlg){
		var i;
		var selLength;
		
		switch (xFlg)
		{
			case 0:
				selLength=document.frmUpLoad.selGyotai.options.length;
				selLength = eval(selLength) -1
				for (i=0;i<=selLength;i++)
				{
					document.frmUpLoad.selGyotai[i].selected=true;
				}		
				break;
			case 1:
				selLength=document.frmUpLoad.selTenpo.options.length;
				selLength = eval(selLength) -1
				for (i=0;i<=selLength;i++)
				{
					document.frmUpLoad.selTenpo[i].selected=true;
				}		
				break;
			default:
		}
		}
	-->
	</script>
	</body>
</html>
<%
end sub
%>
<%
function afGetGyotai
'*********************************************************
'処理概要　:業態データ取得
'更新日付　:2002/09/12 新規作成 by 宮城
'
'*********************************************************
Dim xtemp
	afGetGyotai = false
	
	agstrSQL = "select 業態CD,業態名称 from M_業態 where 企業CD = " & Session("wk_ComCD")
	select case cfMkArraySearchData(agstrSQL,agintGyotaiCnt,agstrGyotai,True)
	case SQL_DATA_NONE
		agintError = 2
		exit function
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetGyotai(serch.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf990")
		agintError = 4
		exit function
	end select
	
	afGetGyotai = true
end function
%>
<%
function afGetTenpo
'*********************************************************
'処理概要　:店舗データ取得
'更新日付　:2002/09/12 新規作成 by 宮城
'          :2010/01/26 Rev 10.1.26 閉店店舗対応 by M.Iiduka
'*********************************************************
Dim aplngTotalData				'検索データ総数
Dim apstrTblData()				'検索結果データ
Dim xTempDay
Dim xTempData()
Dim xTemp
Dim xTempGatsudo
	
	afGetTenpo = false
	
	'M_企業より決算月・決算日を取得
	agstrSQL = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & Session("wk_ComCD")
	select case cfMkArraySearchData(agstrSQL,xTemp,xTempData,true)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'データ無し処理
		agintError = 1
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpo(serch.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf990")
		agintError = 4
		exit function
	end select

	call csGetGetudo(left(cfSetDatetime(),10),xTempData(0,0),xTempData(1,0),xTempGatsudo)	'月度取得
	call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),apstrBaseDate,xTempDay) '月度開始日取得	
	
	'店舗マスタからデータ取得
	agstrSQL = "SELECT M_店舗.店舗CD, 店舗名称 "
	agstrSQL = agstrSQL & " FROM M_店舗 "
	agstrSQL = agstrSQL & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	agstrSQL = agstrSQL & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"		
	agstrSQL = agstrSQL & " WHERE M_店舗.企業CD=" & Session("wk_ComCD")
	agstrSQL = agstrSQL & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	agstrSQL = agstrSQL & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	agstrSQL = agstrSQL & " ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"		
	agstrSQL = agstrSQL & " AND 店舗区分 = 0"
	
	select case cfMkArraySearchData(agstrSQL,agintTenpoCnt,agstrTenpo,True)
	case SQL_DATA_NONE
		agintError = 1
		exit function
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(serch.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf990")
		agintError = 4
		exit function
	end select
	
	afGetTenpo = true
end function
%>
<%
sub asDisplayMsg(xComment)
'*********************************************************
'処理概要　:エラーメッセージ表示
'更新日付　:2002/09/12 新規作成 by 宮城
'
'*********************************************************
Dim xMsg

select case xComment
case 1
	xMsg = "店舗マスタが設定されていません"
case 2
	xMsg = "業態マスタが設定されていません"
case 3
	xMsg = "コントロールマスタが設定されていません</br>管理者に連絡してください"
case 4
	xMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
end select
%>
<body>
	<form  method="post" id="idUpLoad" name="frmUpLoad" action="list.asp" target="fraList">
	<table width="100%" height="100%">
	<tr align="center">
	<td>
		<table>
		<tr>
			<td align="center" valign="center">
				<font color="red"><strong><%=xMsg%></strong></font>
			</TD>
		</tr>
		</table>
	</td>
	</tr>
	</table>
	
	</form>
</body>
</html>
<%
end sub
%>
