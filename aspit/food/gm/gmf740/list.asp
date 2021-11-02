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
'*  ファイル名  : list.asp
'*  機能概要    : 食材一覧
'*  備考        :
'*  更新履歴    : 2001/11/29 Ver 001 版数を001とする  by 山村
'*              : 2013/05/13 Rev 13.5.13 未承認食材のオーダーブック登録対応 by 江崎
'*              : Rev 21.11.02 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3 by 吉村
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
	
	Dim agselTenpo				'選択店舗/業態
	Dim agselBunrui				'選択発注分類
	Dim agintHyoujiCnt			'表示件数
	Dim agintOrder				'業態or店舗(1or0)
	Dim agintSyokuzai			'食材データ表示(0:全,1:済,2:未)
	Dim agstrWhere				'検索条件
	Dim agstrSyokuzaiCD()			'企業食材CD	02/3/8 miyagi
	'add sta Rev 13.5.13
	Dim agintApproval			'企業未承認
	'add end Rev 13.5.13
	
	'メイン
	call Main


Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'変数セット
	if Session("wk_ComType")="2" then
		aglngKigyoCd = Request("selKigyoList")
	else
		aglngKigyoCd = Session("Wk_ComCD")				'ﾛｸﾞｲﾝ企業
	end if
	agselTenpo = Request("selTenpoList")				'選択店舗
	agselBunrui = ccur(Request("selBunruiList"))		'選択発注分類
	agintHyoujiCnt = Request("selHyoujiKensuList")		'表示件数
	agintOrder = Request("rdoOrder")					'業態or店舗
	agintSyokuzai = Request("rdoSelect")				'食材データ表示
	aglngRcdNum = Request("hidRcdNumber")				'検索開始位置
	if aglngRcdNum = "" then aglngRcdNum = 0
	agintKensakuHoukou = Request("hidKensakuHoukou")	'検索方向	
	if agintKensakuHoukou = "" then agintKensakuHoukou = 0
	
	'add sta Rev 13.5.13
	agintApproval = Request("rdoApproval")				'企業未承認
	'add end Rev 13.5.13
	
	'2002/03/08	miyagi
	'業者起動時＆店舗検索時に起動仕入先CDで食材を絞り込むために、食材CDを取得しWhere条件に追加
	if Session("wk_ComType")="2" and (Request("DownLoadFlg") <>"2") then	
		if NOT(afShiiresakiSyokuzai()) then
			exit sub
		end if
	end if
	
	select case Request("DownLoadFlg")
	case "1"
	'ﾀﾞｳﾝﾛｰﾄﾞ
		call asSetWhere(1)
		if not(afGetField()) then exit sub
		exit sub
	case "2"
		call asUpLoad
		exit sub
	case "9"
	case else
		call asSetWhere(0)
		call asGetData		
	end select

	
end sub
%>
<%
function afShiiresakiSyokuzai()
'************************************************************************
'*  関数名　　: afShiiresakiSyokuzai() 
'*  機能概要　: 仕入先起動時
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2002/03/08 Ver 001 版数を001とする  by 宮城
'*            : Rev 13.5.13 未承認食材のオーダーブック登録対応 by 江崎
'*            : Rev 13.5.24 未承認食材のオーダーブック登録対応(レスポンス改善) by 田坂
'************************************************************************
Dim apCnt
Dim apstrSys
	
	afShiiresakiSyokuzai = false
	
	apstrSys = left(cfSetDatetime(),10)
	
	xStr = " SELECT "
	xStr = xStr & "      VM_企業店舗食材.企業食材CD "
	xStr = xStr & " FROM VM_企業店舗食材 "
	
	xStr = xStr & " WHERE VM_企業店舗食材.企業CD = " & aglngKigyoCd
	xStr = xStr & "   AND CASE WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrSys & "'"
	xStr = xStr & "            THEN VM_企業店舗食材.仕入先CD "
	xStr = xStr & "            ELSE VM_企業店舗食材.新仕入先CD END = " & Session("Wk_ComCD")

    xStr = xStr & "    AND EXISTS (  "
    xStr = xStr & "        SELECT "
    xStr = xStr & "              'X'  "
    xStr = xStr & "        FROM "
    xStr = xStr & "            M_業者企業食材 WITH(NOLOCK) "
    xStr = xStr & "        WHERE "
    xStr = xStr & "            M_業者企業食材.企業CD = VM_企業店舗食材.企業CD  "
    xStr = xStr & "            AND M_業者企業食材.企業食材CD = VM_企業店舗食材.企業食材CD  "
    xStr = xStr & "            AND M_業者企業食材.業者食材CD = VM_企業店舗食材.業者食材CD  "
    xStr = xStr & "            AND M_業者企業食材.業者CD = CASE  "
    xStr = xStr & "                WHEN VM_企業店舗食材.新仕入先開始日 > '" & apstrSys & "'"
    xStr = xStr & "                THEN VM_企業店舗食材.仕入先CD  "
    xStr = xStr & "                ELSE VM_企業店舗食材.新仕入先CD  "
    xStr = xStr & "                END "
    xStr = xStr & "    )  "


	If CInt(agintOrder) = 0 Then
		xStr = xStr & " AND VM_企業店舗食材.店舗CD = " & agselTenpo
	Else
        xStr = xStr & "    AND EXISTS (  "
        xStr = xStr & "        SELECT "
        xStr = xStr & "              'X'  "
        xStr = xStr & "        FROM "
        xStr = xStr & "            M_店舗 WITH(NOLOCK) "
        xStr = xStr & "        WHERE "
        xStr = xStr & "            M_店舗.企業CD = VM_企業店舗食材.企業CD  "
        xStr = xStr & "            AND M_店舗.店舗CD = VM_企業店舗食材.店舗CD  "
        xStr = xStr & "            AND M_店舗.業態CD = " & agselTenpo
        xStr = xStr & "    )  "
	End If

	xStr = xStr & " GROUP BY VM_企業店舗食材.企業食材CD " 
	xStr = xStr & "         ,VM_企業店舗食材.業者食材CD "

	'企業未承認が「含む」の場合
	If CInt(agintApproval) = 1 Then
		xStr = xStr & " UNION "
		xStr = xStr & " SELECT "
		xStr = xStr & "       M_業者企業食材.企業食材CD "
		xStr = xStr & "  FROM M_業者企業食材 "
		xStr = xStr & " INNER JOIN M_店舗仕入先選択 "
		xStr = xStr & "         ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD "
		xStr = xStr & "        AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD "
		xStr = xStr & " INNER JOIN M_店舗 "
		xStr = xStr & "         ON M_店舗仕入先選択.企業CD = M_店舗.企業CD "
		xStr = xStr & "        AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD "
		xStr = xStr & " WHERE M_業者企業食材.企業CD = " & aglngKigyoCd
		xStr = xStr & "   AND M_業者企業食材.業者CD = " & Session("Wk_ComCD")
		xStr = xStr & "   AND CASE WHEN M_業者企業食材.取扱終了日 < M_店舗仕入先選択.取引終了日 " 
		xStr = xStr & "            THEN M_業者企業食材.取扱終了日 "
		xStr = xStr & "            ELSE M_店舗仕入先選択.取引終了日 END >= '" & apstrSys & "'"

		If CInt(agintOrder) = 0 Then
			xStr = xStr & " AND M_店舗.店舗CD = " & agselTenpo
		Else
			xStr = xStr & " AND M_店舗.業態CD = " & agselTenpo
		End If

		xStr = xStr & " GROUP BY M_業者企業食材.企業食材CD " 
		xStr = xStr & "         ,M_業者企業食材.業者食材CD "
	End If
	'upd end Rev 13.5.13

	'検索データの取得
	select case cfMkArraySearchData(xStr,apCnt,agstrSyokuzaiCD,true)
	case SQL_NG
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_DEL
		call asDisplayMsg(2)
		exit function
	case SQL_DATA_NONE
		call asDisplayMsg(1)
		exit function
	case else
	
	end select
	
	afShiiresakiSyokuzai = true
		 
end function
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
	Session("UploadFileName") = "orderbook"
	
%>
<script language="JavaScript">
//送信ﾌｧｲﾙﾁｪｯｸ
function aschkFileNM(){
	var apFile = document.frmUpLoad.uploadFile1.value;
	var apFileLen = apFile.length;
    var apPathLen = apFile.length - 13;
    var apFileNm = apFile.substring(apPathLen,apFileLen);
    
	if (apFile == ""){
	   alert("ファイル名を入力してください！");
	   return;}
	if (apFileNm != 'orderbook.csv'){
	   alert("ファイル名が<orderbook.csv>ではありません！");}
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
sub asSetWhere(apPhase)
'************************************************************************
'*  関数名　　: asSetWhere(apPhase) 
'*  版数　　　: 001
'*  機能概要　: 検索条件の作成
'*  引数　　　: apPhase:ﾌｪｰｽﾞ 0:検索時 1:ダウンロード時 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/10 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2002/03/08 Ver 002 仕入先起動＆店舗選択時の食材の絞込み追加  by 宮城
'*  更新履歴  : 2013/05/13 Rev 13.5.13 未承認食材のオーダーブック登録対応 by 江崎
'************************************************************************
Dim apintidx
Dim apFlg

on error resume next
	'WHERE文作成
	agstrWhere = "企業CD = " & aglngKigyoCd & " AND 発注分類CD = " & agselBunrui & " "
	
	if cint(agintOrder)=0 then
		agstrWhere = agstrWhere & " AND 店舗CD = " & agselTenpo & " "
	else
		agstrWhere = agstrWhere & " AND 業態CD = " & agselTenpo & " "
	end if
	
	if cstr(apPhase)<>"1" then
		select case cint(agintSyokuzai)
		case 1
			agstrWhere = agstrWhere & " AND 選択ﾌﾗｸﾞ = 1 " 
		case 2
			agstrWhere = agstrWhere & " AND 選択ﾌﾗｸﾞ = 0 " 
		case else
		end select
	end if
	
	'02/03/08	miyagi 仕入先&業態選択時にVM_企業店舗食材から取得した食材CDでマッチング
	if Session("wk_ComType")="2" then
		for apintidx = 0 to ubound(agstrSyokuzaiCD,2)
			if apFlg = 0 then
				agstrWhere = agstrWhere & " AND (企業食材CD = '" & agstrSyokuzaiCD(0,apintidx) & "'"
				apFlg = 1
			else
				agstrWhere = agstrWhere & " or 企業食材CD = '" & agstrSyokuzaiCD(0,apintidx) & "'"
			end if
		next
		if apFlg = 1 then
			agstrWhere = agstrWhere & ")"
		end if
	end if
	
	'add sta Rev 13.5.13
	If Session("wk_ComType") = "2" Then
		'検索条件に承認ﾌﾗｸﾞを設定
		If CInt(agintApproval) = 0 Then
			agstrWhere = agstrWhere & " AND 承認ﾌﾗｸﾞ = 1 " 
		End If
	Else
		agstrWhere = agstrWhere & " AND 承認ﾌﾗｸﾞ = 1 " 
	End If
	'add end Rev 13.5.13
	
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
'************************************************************************
Dim apstrView 

	if cint(agintOrder)=0 then
		apstrView = "VM_店舗ｵｰﾀﾞﾌﾞｯｸDL"
	else
		apstrView = "VM_業態ｵｰﾀﾞﾌﾞｯｸDL"
	end if

	
	xStr = "SELECT 企業食材CD,企業食材名称,選択ﾌﾗｸﾞ,CASE WHEN 優先順位 IS NULL THEN 9999 ELSE 優先順位 END 優先順位 " & _
	       "FROM " & apstrView     
	xStr = xStr & " WHERE " & agstrWhere & " " & _
	              " ORDER BY 選択ﾌﾗｸﾞ DESC,優先順位,企業食材CD"
	
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xStr,agintKensakuHoukou,agintHyoujiCnt,aglngRcdNum,aglngSearchCnt,agstrSearchData,True)
	
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL	
		call asDisplayMsg(1)		'データ無し処理
	case SQL_NG			
		call asDisplayMsg(99)		'DBエラー時の処理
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
'*              : 2013/05/13 Rev 13.5.13 未承認食材のオーダーブック登録対応 by 江崎
'*              : Rev 21.11.02 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3 by 吉村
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
    <table width="575px" border="0" height="98%" cellspacing="1" cellpadding="0">
    <tr height="46px">
        <td valign="bottom">
            <table WIDTH="550px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
            <tr>
                <td NOWRAP align="right" height="20px" valign="middle" width="25%"><%=apblnBackBtn%></td>
                <td width="50%" align="center">
                    <table WIDTH="250px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2">
                        <tr>
                            <td width="100%" height="20px" align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
                            <font color="white">件数：</font>
                            <font color="white"><strong><% = aglngSearchCnt %></strong></font>
                            <font color="white">件（<% = aglngRcdNum/agintHyoujiCnt+1%> / <% = (aglngSearchCnt+agintHyoujiCnt-1)\agintHyoujiCnt %>ページ）</font>
                        </td>
                    </tr>
                    </table>
                </td>
                <td NOWRAP align="left" height="20px" valign="middle" width="25%"><%=apblnNextBtn%></td>
            </tr>
            </table>
            <table width="550px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
                 bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
            <!--ﾍｯﾀﾞｰ部-->
            <tr height="20px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
                <td width="25%"><font color="white">企業食材コード</font></td>
                <td width="50%"><font color="white">企業食材名称</font></td>
                <td width="10%"><font color="white">選択</font></td>
                <td width="15%">
                    <font color="white">優先順位</font>
                    <form action="command.asp?hidCommandPhase=1" method="post" name="frmCommand" target="fraCommand"></form>
                    <form action="list.asp" method="post" name="frmChgPage" target="fraList">
                        <input type="hidden" name="hidKensakuHoukou">
                        <input type="hidden" name="selTenpoList" value=<% = agselTenpo %>>
                        <input type="hidden" name="selBunruiList" value=<% = agselBunrui %>>
                        <input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiCnt %>>
                        <input type="hidden" name="rdoOrder" value=<% = agintOrder %>>
                        <input type="hidden" name="rdoSelect" value=<% = agintSyokuzai %>>
                        <input type="hidden" name="rdoApproval" value=<% = agintApproval %>>
                        <input type="hidden" name="selKigyoList" value=<%= Request("selKigyoList")%>>
                        <input type="hidden" name="DownLoadFlg">
                        <input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
                    </form>
                </td>
            </tr>
            </table>
        </td>
    </tr>
<%	
	'結果表示	
Dim aplngIdx	'ループカウンタ
Dim apstrHTML	'確認部HTML
Dim apstrColor	'bgcolor
%>
    <!--明細-->
    <tr>
        <td valign="top">
            <DIV style="width: 568px; height: 96%; overflow-x:hidden; overflow-y:auto;"><%'※テーブルが幅550px、コンテナ領域が幅568px%>
            <table width="550px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = WORK_TABLE_BORDERCOLOR %> 
             bordercolordark=<% = WORK_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = WORK_TABLE_BORDERCOLORLIGHT %>>
    <%
    aplngIdx = 0
    Do until aplngIdx > ubound(agstrSearchData,2)
%>  
            <tr height="20px" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
                <td width="25%" align="right">&nbsp;<% =agstrSearchData(0,aplngIdx)%></font></td>
                <td width="50%" align="left">&nbsp;<% =agstrSearchData(1,aplngIdx)%></font></td>
                <td width="10%" align="center"><% =afResetData2(agstrSearchData(2,aplngIdx))%></font></td>
                <td width="15%" align="right">&nbsp;<% =afResetData(agstrSearchData(3,aplngIdx))%></font></td>
            </tr>
<%      
        aplngIdx = aplngIdx + 1
    Loop
    %>
            </table>
            </DIV>
        </td>
    </tr>
    </table>
    </center>
<%
end sub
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
'*  更新履歴　: 2001/12/10 Ver 001 版数を001とする  by 山村
'*  更新履歴  : 2013/05/13 Rev 13.5.13 未承認食材のオーダーブック登録対応 by 江崎
'************************************************************************
Dim apstrResultFlg
Dim aplngCnt
Dim apstrField()
Dim apstrDowloadKey
Dim apIdx
Dim apstrView 
Dim apTempCd
Dim apResult


	if cint(agintOrder)=0 then
		apstrView = "VM_店舗ｵｰﾀﾞﾌﾞｯｸDL"
	else
		apstrView = "VM_業態ｵｰﾀﾞﾌﾞｯｸDL"
	end if

	afGetField = false		'戻り値初期化
		
	'ﾌｨｰﾙﾄﾞ名取得
	xStr = "SELECT " 
	xStr = xStr & "       dbo.syscolumns.name" 
	xStr = xStr & "      ,dbo.syscolumns.colorder "
	xStr = xStr & "  FROM dbo.sysobjects "
	xStr = xStr & "  LEFT JOIN dbo.syscolumns ON "
	xStr = xStr & "       dbo.sysobjects.id = dbo.syscolumns.id "
	xStr = xStr & " WHERE dbo.sysobjects.name = '" & apstrView & "' "
	'add sta Rev 13.5.13
	xStr = xStr & "   AND dbo.syscolumns.name <> '承認ﾌﾗｸﾞ' "
	'add end Rev 13.5.13
	xStr = xStr & " ORDER BY dbo.syscolumns.colorder "

	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,aplngCnt,apstrField,true)
	
	select case agintResultFlg
	case SQL_NG
		call asDisplayMsg(99)
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(2)
	case else
		apstrDowloadKey=""
		for apIdx=0 to ubound(apstrField,2)
			select case apstrField(0,apIdx)
			'ダウンロードしない項目
			case ""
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
'		apTempCd=Session("wk_ComCD")
'		Session("wk_ComCD")=aglngKigyoCd
		agstrWhere = " AND " & agstrWhere 
	
		apResult = afDownLoadSQL(apstrView,apstrDowloadKey,"企業CD",agstrWhere,"orderbook",true,aglngKigyoCd)
'		Session("wk_ComCD")=apTempCd

		select case apResult
		case SQL_NG	'ﾃﾞｰﾀ取得失敗
			call asDisplayMsg(99)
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
function afResetData(apstrJuni)
'************************************************************************
'*  関数名　　: afResetData 
'*  版数　　　: 001
'*  機能概要　: 優先順位の再セット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/10 Ver 001 版数を001とする  by 山村
'************************************************************************
	afResetData=""
	if cint(apstrJuni)=9999 then
		afResetData=""
	else
		afResetData=apstrJuni
	end if

end function
%>

<%
function afResetData2(apintFlg)
'************************************************************************
'*  関数名　　: afResetData2
'*  版数　　　: 001
'*  機能概要　: 選択ﾌﾗｸﾞの再セット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/10 Ver 001 版数を001とする  by 山村
'************************************************************************
	afResetData2=""
	if cint(apintFlg)=0 then
		afResetData2="　"
	else
		afResetData2="○"
	end if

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
Dim apintPhase

	apintPhase = 0
	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
		apintPhase = 1
	case 2
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください"
	case 3
		apstrMsg = "コントロールマスタが正しく設定されていません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select

%>
<body onload="frmCommand.submit();">
	<table width="100%" height="100%">
	<form action="command.asp?hidCommandPhase=<% =cint(apintPhase) %>" method="post" name="frmCommand" target="fraCommand"></form>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="selTenpoList" value=<% = agselTenpo %>>
		<input type="hidden" name="selBunruiList" value=<% = agselBunrui %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiCnt %>>
		<input type="hidden" name="rdoOrder" value=<% = agintOrder %>>
		<input type="hidden" name="rdoSelect" value=<% = agintSyokuzai %>>
<!-- add sta Rev 13.5.13 -->
		<input type="hidden" name="rdoApproval" value=<% = agintApproval %>>
<!-- add sta Rev 13.5.13 -->
		<input type="hidden" name="DownLoadFlg">
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>></form>
	<tr><td align="center" valign="center">
		<strong><font color="red"><%=apstrMsg%></font></strong></td></tr>
	</table>
</body>
</html>
<%
end sub
%>

<%
function afDownLoadSQL(apstrTblNm,apsteSelLine,apstrKeyNm,apstrWhere,apstrDownNm,apFlg,apKyeyCd)
'************************************************************************
'*  関数名　　	: afDownLoadSQL
'*  版数　　　	: 001
'*  機能概要　	: ﾃﾞｰﾀﾀﾞｳﾝﾛｰﾄﾞ用SQL文作成(csv)
'*  引数　　　	: apstrTblNm:ﾃｰﾌﾞﾙ名称,apsteSelLine:選択項目(カンマ編集)
'*				: apstrKeyNm:Keyﾁｪｯｸ(企業CD) apstrWhere:where条件
'*				: apstrDownNm:ﾀﾞｳﾝﾛｰﾄﾞFile名
'*				: apFlg: true:最終行ﾌﾗｸﾞﾀﾞｳﾝﾛｰﾄﾞ false:最終行ﾌﾗｸﾞ無(項目名のみ)
'*  戻り値　　	: SQL_DATA_NONE,SQL_DATA_DEL, ﾃﾞｰﾀ無し,SQL_NG 異常終了,SQL_SUCCESS 成功
'*      　　　	: 
'*  備考　　　	: cfDownLoadSQLのダウンロードファイル名称指定版
'*  更新履歴　	: 2001/11/30 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrResultFlg
Dim aglngCnt
Dim agstrField()
Dim	apintIdx		'ｶｳﾝﾀ
Dim aglngDataCnt
Dim agstrTblData()
Dim apstrGroup
Dim apselKeyNm

	'ﾌｨｰﾙﾄﾞ名取得
	xStr = "SELECT dbo.syscolumns.name,CASE WHEN dbo.syscolumns.xtype=167 THEN 0 ELSE 1 END " & _
		   "FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " & _
		   "dbo.sysobjects.id=dbo.syscolumns.id " & _
		   "WHERE dbo.sysobjects.name= '" & apstrTblNm & "' " & _
		   "AND dbo.syscolumns.colorder IN (" & apsteSelLine & ") " & _
		   "ORDER BY dbo.syscolumns.colorder"

	'検索データの取得
	apstrResultFlg = cfMkArraySearchData(xStr,aglngCnt,agstrField,true)
	
	if apstrResultFlg <> SQL_SUCCESS then
		cfDownLoadSQL2 = apstrResultFlg		'2を追加 miyagi
		exit function
	end if

	'SQL文作成
	xStr = "SELECT "
	apstrGroup = "GROUP BY "
	apintIdx = 0
	Do until apintIdx > aglngCnt - 1
		if xStr <> "SELECT " then
			xStr = xStr & ","
			apstrGroup= apstrGroup & ","
		end if
		
		xStr = xStr & agstrField(0,apintIdx)
		apstrGroup = apstrGroup & agstrField(0,apintIdx)
		apintIdx = apintIdx + 1
	loop
	
	
	if isnull(apstrKeyNm) then
		xStr = xStr & " FROM " & apstrTblNm
	else
		xStr = xStr & " FROM " & apstrTblNm & " WHERE " & apstrKeyNm & " = " & clng(apKyeyCd)
	end if
	
	if not(isnull(apstrWhere)) then
		xStr = xStr & " " & apstrWhere & " " & apstrGroup
	else
		xStr = xStr & " " & apstrGroup
	end if

	'検索データの取得
	apstrResultFlg = cfMkArraySearchData(xStr,aglngDataCnt,agstrTblData,true)

	if apstrResultFlg <> SQL_SUCCESS then
		cfDownLoadSQL2 = apstrResultFlg		
		exit function
	end if

	'ダウンロード
	call csDownLoad(agstrField,agstrTblData,apstrDownNm,false,apFlg)
			
end function
%>
