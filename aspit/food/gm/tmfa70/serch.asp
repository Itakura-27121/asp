<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  関数名　　: serch.asp() 
'*  版数　　　: 001
'*  機能概要　: ｱｯﾌﾟﾛｰﾄﾞ用HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴		: 2004/07/27 Ver 001 版数を001とする  by toho大森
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
Dim apFcOwnerKigyoCd		'FCｵｰﾅｰ企業CD(ﾛｸﾞｲﾝ企業)

Dim apstrKigyoData()		'企業検索結果データ
Dim aglngKigyoCnt			'企業検索データ総数
Dim apstrKigyoResult		'検索結果フラグ
Dim apstrTenpoData()		'店舗保存配列
Dim aglngTenpoCnt			'店舗保存配列・件数
Dim apstrTenpoResult		'検索結果フラグ
Dim apstrGyotaiData()		'業態保存配列
Dim aglngGyotaiCnt			'業態保存配列・件数
Dim apstrGyotaiResult		'検索結果フラグ

Dim agstrGyotai()
Dim agintGyotaiCnt
Dim agstrTenpo()
Dim agintTenpoCnt

Dim agstrSQL
Dim agintError
	
	call main
	
sub main
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴		: 2004/07/27 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'HTML作成
	Dim apstrDir

	'ログイン情報から企業CDを変数に格納
	apFcOwnerKigyoCd = Session("wk_ComCD")
	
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

	'FC企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then
		call asDisplayMsg(agintError)
		exit sub
	end if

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

	cgstrSecondValueNm	= "valTenpo"								'リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm   = "txtTenpo"								'リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット

	cgstrSecondValueNm	= "valGyotai"								'リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm   = "txtGyotai"								'リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntGyotai"								'リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrGyotaiData,cgintSecond)					'配列セット(業態)
	call csMakeSecondArray(apstrGyotaiResult,aglngGyotaiCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue
%>
<body onload="csChgSecondListValue(frmUpLoad.selGyotai,0,null,false,false,valGyotai,txtGyotai,cntGyotai);
              csChgSecondListValue(frmUpLoad.selTenpo,0,null,false,false,valTenpo,txtTenpo,cntTenpo);
			  frmUpLoad.selGyotai.selectedIndex=-1;
			  frmUpLoad.selTenpo.selectedIndex=-1;
			  ">
	<form method="post" id="idUpLoad" name="frmUpLoad" action="hed.asp" target="fraTenpo">
	<input type="hidden" name="hidKigyoCd" value="<% = apFcOwnerKigyoCd %>">

	<table border="0" width="100%" height="100%">
	<tr><td align="center" valign="center">
		<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<!--企業名-->
		<tr height="21px">
			<td nowrap width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">企業名(R)</font></td>
			<td nowrap width="300px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left" 
				 onchange="csChgSecondListValue(frmUpLoad.selGyotai,this.selectedIndex,null,false,false,valGyotai,txtGyotai,cntGyotai);
				           csChgSecondListValue(frmUpLoad.selTenpo,this.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo);
				           frmUpLoad.selGyotai.selectedIndex=-1;
				           frmUpLoad.selTenpo.selectedIndex=-1;
				           hidKigyoCd.value=selKigyoList.value">
				<%
				call csMakeList(apstrKigyoData,0,1,null,false,aglngKigyoCnt)
				%>	
				</select></td></tr>
		</table>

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
				<select name="selGyotai" multiple="1" style="width: 200px">
					<%call csMakeList(apstrGyotaiData,0,1,null,false,aglngGyotaiCnt)%>
				</select>
			</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="200px" nowrap>
				<select name="selTenpo" multiple="1" style="width: 200px">
					<%call csMakeList(apstrTenpoData,0,1,null,false,aglngTenpoCnt)%>
				</select>
			</td>
		</tr>
		</table>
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
function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴		: 2004/07/27 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql 
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = "SELECT M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付 FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " LEFT JOIN M_企業修正" 
	xSql = xSql & " ON M_企業.企業CD=M_企業修正.企業CD" 
	xSql = xSql & " GROUP BY  M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ,売上初期日付"
	xSql = xSql & " ORDER BY 1" 

	'検索データの取得
	apstrKigyoResult = cfMkArraySearchData(xSql,aglngKigyoCnt,apstrKigyoData,True)		
	select case apstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintError = 0
		exit function
	case SQL_NG
	'Dbエラー時処理
		agintError = 4
		exit function
	end select
	
	afGetKigyoM = true	'戻値セット
	
end function
%>

<%
function afGetGyotai
'*********************************************************
'*  機能概要		: 業態データ取得
'*  更新履歴		: 2004/07/27 Ver 001 版数を001とする  by toho大森
'*********************************************************
	Dim xtemp

	afGetGyotai = false
	
	agstrSQL = "SELECT M_業態.企業CD,M_業態.業態CD,業態名称 FROM M_業態 "
	agstrSQL = agstrSQL & "INNER JOIN M_店舗 ON "
	agstrSQL = agstrSQL & "M_業態.企業CD = M_店舗.企業CD AND "
	agstrSQL = agstrSQL & "M_業態.業態CD = M_店舗.業態CD "

	agstrSQL = agstrSQL & "WHERE M_店舗.店舗CD IN ( "
	agstrSQL = agstrSQL & "SELECT 店舗CD FROM M_店舗 "
	agstrSQL = agstrSQL & "WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0) "
	agstrSQL = agstrSQL & "GROUP BY M_業態.企業CD,M_業態.業態CD,業態名称 "
	agstrSQL = agstrSQL & "ORDER BY M_業態.企業CD,M_業態.業態CD"

	apstrGyotaiResult = cfMkArraySearchData(agstrSQL,aglngGyotaiCnt,apstrGyotaiData,True)
	select case apstrGyotaiResult
	case SQL_DATA_NONE
		agintError = 2
		exit function
	case SQL_NG
		agintError = 4
		exit function
	end select
	
	afGetGyotai = true

end function
%>

<%
function afGetTenpo
'*********************************************************
'*  機能概要		: 店舗データ取得
'*  更新履歴		: 2004/07/27 Ver 001 版数を001とする  by toho大森
'*********************************************************
	Dim xtemp

	afGetTenpo = false
	
'	agstrSQL = "SELECT 店舗CD,店舗名称 FROM M_店舗 "
'	agstrSQL = agstrSQL & "WHERE 企業CD = " & apFcOwnerKigyoCd & " AND 店舗区分 = 0"
	agstrSQL = "SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
	agstrSQL = agstrSQL & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
	agstrSQL = agstrSQL & " ORDER BY 1,3"

	apstrTenpoResult = cfMkArraySearchData(agstrSQL,aglngTenpoCnt,apstrTenpoData,True)
	select case apstrTenpoResult
	case SQL_DATA_NONE
		agintError = 1
		exit function
	case SQL_NG
		agintError = 4
		exit function
	end select
	
	afGetTenpo = true

end function
%>

<%
sub asDisplayMsg(xComment)
'*********************************************************
'*  機能概要		: エラーメッセージ表示
'*  更新履歴		: 2004/07/27 Ver 001 版数を001とする  by toho大森
'*********************************************************
Dim xMsg

select case xComment
case 0
	xMsg = "企業マスタが設定されていません"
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
	<form method="post" id="idUpLoad" name="frmUpLoad" action="list.asp" target="fraList">
	<table width="100%" height="100%">
	<tr align="center">
	<td>
		<table>
		<tr>
			<td align="center" valign="center">
				<font color="red"><strong><%=xMsg%></strong></font>
			</td>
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