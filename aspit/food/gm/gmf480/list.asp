<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*	ファイル名	: meisai.asp
'*	機能概要	: 明細画面を表示
'*	備考		:
'*	更新履歴	: 2001/05/09 Ver 001 版数を001とする  by 中本
'*	更新履歴	: 2005/07/29 Ver 002 UL/DL改変(配送部門・配送パターン・店舗単価適用区分)対応　by toho大森
'*	更新履歴	: 2005/08/17 Rev5.8.17 表示項目に単価適用区分を追加 by 安倍
'*				: 2012/02/27 Rev12.2.27 特定企業（6342502:亀の井）のみダウンロードファイルのヘッダなし、食材CDの[]とじを行わない by 田中
'*				: 2013/02/08 Rev 13.2.8  項目『自社管理項目』追加 by 渡邉
'*				: Rev 13.3.21  メモリ不足エラー対応 by吉村
'*				: Rev 13.5.27  項目『ロス管理対象区分』『新半製品開始日』『新半製品原価』追加 by 佐藤
'*				: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
	Dim aglngRcdNum					'レコードナンバー
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ

	dim aglngKigyoCd				'引継企業CD
	dim agstrUserId					'引継ﾕｰｻﾞID
	
	Dim aglngTotalData				'検索データ総数
	
	'定数宣言
	Dim HYOUJI_KENSU 			'表示件数			 	
	
	Dim aglngDaibunruiCd			'引継大分類CD
	Dim aglngShiiresakiCd			'引継仕入先CD
	
	Dim agstrDaibunrui				'引継大分類CD
	Dim agstrShiiresaki				'引継仕入先CD
	Dim agstrROWCOLOR()				'行の色
	Dim agstrWhere					'Where文
	Dim agintUnmatch 
	Dim apintTokusyuFlg				'食材特殊フォーマット使用フラグ
		
	Const P_CON_TOKUTEI_KIGYOCD = "6342502"	'特定企業CD（6342502:亀の井）
	
	'メイン
	call Main
	
sub Main()
'************************************************************************
'*  関数名　　: Sub Main() 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/07/25 Ver 001 by 宮城
'************************************************************************
	'セッションチェック
	if not cfSessionChk then exit sub
		
	'初期検索時Session変数をセット
	if Request("hidKensakuHoukou") = "" then
		'引継企業CD
		aglngKigyoCd = ccur(Request("hidKigyoCd"))
		'引継ﾕｰｻﾞID
		agstrUserId = Request("hidUserId")
		'引継大分類コード
		aglngDaibunruiCd = Request("selDaibunruiList")		
		agstrDaibunrui = Request("selDaibunruiList")
		'引継仕入先コード
		aglngShiiresakiCd = Request("selShiiresakiList")
		agstrShiiresaki	= Request("selShiiresakiList")
	else
		'引継企業CD
		aglngKigyoCd = Request("hidKigyoCd")
		'引継ﾕｰｻﾞID
		agstrUserId = Request("hidUserId")
		'引継大分類コード
		aglngDaibunruiCd = Request("hidDaibunruiCd")	
		agstrDaibunrui = Request("hidDaibunruiCd")
		'引継仕入先コード
		aglngShiiresakiCd = Request("hidShiiresakiCd")		
		agstrShiiresaki	= Request("hidShiiresakiCd")
	end if
	
	HYOUJI_KENSU = ccur(request("selKensu"))
	
	select case Request("DownLoadFlg")
	case "1"
		'ﾀﾞｳﾝﾛｰﾄﾞ
		call asSet_DownLoadFile	
		exit sub
	case "2" 
		call asUpLoad
		exit sub
	case else 
		'明細表示
		call asMeisaiHTML	
	end select
	
End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/09 Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2001/05/25 Ver 001 UL/DL対応  by 山村
'*  更新履歴　: 2001/12/13 Ver 002 相場品名称変更  by 宮城
'*  更新履歴　: 2002/07/26 Ver 003 Viewから取得  by 宮城
'************************************************************************
	
	call asMakeSql

	'検索開始レコード位置設定
	aglngRcdNum = clng(Request("hidRcdNumber"))
	
	'検索データの取得
	if Request("hidKensakuHoukou") = "000" then
		if aglngRcdNum <> 0 then
			agblnResultFlg = cfMkSearchTbl(xStr,1,HYOUJI_KENSU,aglngRcdNum-HYOUJI_KENSU,aglngTotalData,agstrTblData,True)
		else
			agblnResultFlg = cfMkSearchTbl(xStr,0,HYOUJI_KENSU,aglngRcdNum,aglngTotalData,agstrTblData,True)
		end if		
	else
		agblnResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),HYOUJI_KENSU,aglngRcdNum,aglngTotalData,agstrTblData,True)
	end if

	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		Call csOutputLogtxt(Err.Number, "asMeisaiHTML(list.asp):" & Err.Description & "：" & xStr, "Error", "gmf480")
		call asErrorHTML(SQL_NG)
		exit sub
	case else
	'HTML文作成
		call asEditHTML
	end select	
End sub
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
'*  更新履歴　: 2001/05/24 Ver 001 版数を001とする  by 山村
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
		call asDisplayMsg(4)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		Session("UploadFileSavePath") = objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")
	end if

	'データベース接続解除
	call cfCloseDatabase
	
	'アップロードファイル名指定
	Session("UploadFileName") = "M_Ksyokuzai"
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>	
<script language="JavaScript">
//送信ﾌｧｲﾙﾁｪｯｸ
function aschkFileNM(){
	var apFile = document.frmUpLoad.uploadFile1.value;
	//var apFileLen = apFile.length;
    //var apPathLen = apFile.length - 15;
    //var apFileNm = apFile.substring(apPathLen,apFileLen);
    var apFileNm = apFile.substring(apFile.lastIndexOf("\\")+1, apFile.length);
    
	if (apFile == ""){
	   alert("ファイル名を入力してください！");
	   return;}
	if (apFileNm != 'M_Ksyokuzai.csv'){
	   alert("ファイル名が<M_Ksyokuzai.csv>ではありません！");}
	else{
	   document.frmUpLoad.submit();}
	return;
}

//-->
</script>

<body onload="frmCommand.submit();">
	<table border=0 width=100% height=100%>
	<form enctype="multipart/form-data"  method="post" id="idUpLoad" name="frmUpLoad"
	action="../../common/upload.asp">
	<tr><td align=center valign=center>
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
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/09 Ver 001 版数を001とする  by 中本
'************************************************************************
	'HTML作成
	Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
	Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
	Dim i
	%>
	
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>	
	
	
<body onload="CommandRedrawOK();ajPrevOK();">

	<% 
	'ページ判定処理
	select case agblnResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn = ""
		apblnBackBtn = "<input type=button value='前のデータ' name=btnBack onclick='frmChgPage.hidKensakuHoukou.value=2;ajDisable();frmChgPage.submit();'>"
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn = "<input type=button value='次のデータ' name=btnNext onclick='frmChgPage.hidKensakuHoukou.value=1;ajDisable();frmChgPage.submit();'>"
		apblnBackBtn = "<input type=button value='前のデータ' name=btnBack onclick='frmChgPage.hidKensakuHoukou.value=2;ajDisable();frmChgPage.submit();'>"
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn = "<input type=button value='次のデータ' name=btnNext onclick='frmChgPage.hidKensakuHoukou.value=1;ajDisable();frmChgPage.submit();'>"
		apblnBackBtn = ""
	end select
	
	%>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
	<table width=100% height="<%=(ubound(agstrTblData,2) + 1) * 22 + ubound(agstrTblData,2) + 1 + 82%>px" align=center>
	<tr width="*" height="*">
	<td width=530px>
	<div id="Layer_Left" style="position:absolute; width:100%; height:100%; z-index:1; left: 5px; top: 5px;">
	<table WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
		<tr>
			<td NOWRAP align=center height=20px valign=middle width="25%">
			<%=apblnBackBtn%></td>
			<td width=50% align=center>
			<table WIDTH=280px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2>
			<tr>
				<td width=100% height=26px align=center bgcolor=<%=MASTER_TABLE_TITLE%>>
				<font color=white>件数：</font>
				<font color=white><STRONG><% = aglngTotalData %></STRONG></font>
				<font color=white>件(</font>
				<%if ccur(aglngTotalData) <= ccur(HYOUJI_KENSU) then%>
					<font color=white>1</font>
				<%else%>
				<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(this.value);">
				<%for i=1 to ccur((aglngTotalData+HYOUJI_KENSU-1)\HYOUJI_KENSU)
					if i = clng(aglngRcdNum)/clng(HYOUJI_KENSU)+1 then
						%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
					else
						%><OPTION value="<%=i%>"><%=i%></OPTION><%
					end if
				next%></SELECT>
				<%end if%>
				<font color=white>/ <% = (aglngTotalData+HYOUJI_KENSU-1)\HYOUJI_KENSU %>ページ）</FONT></td></tr></table></td>
			<td NOWRAP align=center height=20px valign=middle width="25%">
			<%=apblnNextBtn%></td>
	</tr></table>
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
'*  関数名　　: Sub asListHTML_Main() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/09 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngIdx			'ループカウンタ
	Dim apstrEigyoshoNm		'営業所名
	Dim apstrlinkHtml_H		'リンクのHTML文
	Dim apstrPara1			'パラメータ1
	Dim apstrPara2			'パラメータ2
	Dim apstrPara3			'パラメータ3
	Dim apstrPara4			'パラメータ4
	Dim apstrPara5			'パラメータ5
	Dim apstrPara6			'パラメータ6
	Dim apstrSyonin			'承認
%>
	<table WIDTH="530px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height=22px>
		    <TD align="center" bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="5%"><FONT color="white">承認</FONT></TD>
		    <TD align="center" bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="19%"><FONT color="white">食材コード</FONT></TD>
			<TD align="center" bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="38%"><FONT color="white">企業食材名</FONT></TD>
			<TD align="center" bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="38%"><font color="white">仕入先名称</font>
				<input type="hidden" name="hidKensakuHoukou">
				<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
				<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
				<input type="hidden" name="hidUserId" value="<% = agstrUserId %>">
				<INPUT type="hidden" name="hidRecCnt" value="<%=ubound(agstrTblData,2)%>"> <%'表示行数%>
				<INPUT type="hidden" name="hidDaibunruiCd" value="<%=agstrDaibunrui%>">
				<INPUT type="hidden" name="hidShiiresakiCd" value="<%=agstrShiiresaki%>">
				<input type="hidden" name="DownLoadFlg">
				<input type="hidden" name="chkUse" value="<%=request("chkUse")%>">
				<input type="hidden" name="chkNoUse" value="<%=request("chkNoUse")%>">
				<input type="hidden" name="chkUnMatch" value="<%=request("chkUnMatch")%>">
				<input type="hidden" name="chkUnMisiyou" value="<%=request("chkUnMisiyou")%>">
				<input type="hidden" name="selKensu" value="<%=HYOUJI_KENSU%>">
				<input type="hidden" name="chkNowUse" value="<%=request("chkNowUse")%>">
				<input type="hidden" name="txtFrom" value="<%=request("txtFrom")%>">
				<input type="hidden" name="txtTo" value="<%=request("txtTo")%>">
				<input type="hidden" name="txtName" value="<%=request("txtName")%>"></td>
		</tr>
<%		redim agstrROWCOLOR(ubound(agstrTblData,2))
		for aplngIdx = 0 to ubound(agstrTblData,2)
			'デフォルトの行色
			agstrROWCOLOR(aplngIdx) = "Khaki"
			'半製品区分=0(:食材)か？
			apstrSyonin = "　"
			'承認済み
			apstrPara6 = 5
			
			'半製品区分
			if agstrTblData(12,aplngIdx) = "0" then
				'企業食材と業者食材がくっついてない＆企業反映日付が入ってる場合
				if cint(agstrTblData(38,aplngIdx)) = 0 and (isnull(agstrTblData(34,aplngIdx)) = false and agstrTblData(34,aplngIdx) <> "") then
					agstrROWCOLOR(aplngIdx) = "DarkGray"
					apstrPara6 = 4
				end if	
				'登録日付(または修正日付) > 企業反映日付 の場合、カーキ色表示して承認の項目に「未」を表示			
				if (isnull(agstrTblData(34,aplngIdx)) = false and agstrTblData(34,aplngIdx) <> "") and ((isnull(agstrTblData(33,aplngIdx)) = false and agstrTblData(33,aplngIdx) <> "") or (isnull(agstrTblData(32,aplngIdx)) = false and agstrTblData(32,aplngIdx) <> "")) then
					'修正日付 > 企業反映日付か? 
					if (isnull(agstrTblData(33,aplngIdx)) = false and agstrTblData(33,aplngIdx) <> "") then
						if (agstrTblData(33,aplngIdx) > agstrTblData(34,aplngIdx)) then
							apstrSyonin = "未"
							agstrROWCOLOR(aplngIdx) = MASTER_TABLE_FIELD
							'更新
							apstrPara6 = 3
						end if
					else 
					'登録日付 > 企業反映日付か？ 
						if(isnull(agstrTblData(32,aplngIdx)) = false and agstrTblData(32,aplngIdx) <> "") then
							if (agstrTblData(32,aplngIdx) > agstrTblData(34,aplngIdx)) then
								apstrSyonin = "未"
								agstrROWCOLOR(aplngIdx) = MASTER_TABLE_FIELD
								'通常新規
								apstrPara6 = 2
							end if
						end if
					end if
				else
					'未承認＆新規時
					if(isnull(agstrTblData(32,aplngIdx)) = false and agstrTblData(32,aplngIdx) <> "") and (isnull(agstrTblData(34,aplngIdx)) = true or agstrTblData(34,aplngIdx) = "") then		
						apstrSyonin = "未"
						agstrROWCOLOR(aplngIdx) = MASTER_TABLE_FIELD
						apstrPara6 = 1
					end if
				end if	
				'業者と企業の各単価がアンマッチの場合、色替え
				if cint(agstrTblData(40,aplngIdx)) = 1 then
					agstrROWCOLOR(aplngIdx) = MASTER_TABLE_SUBFIELD
				end if
				
				'****　未使用食材一覧
				if cstr(agstrTblData(52,aplngIdx)) < Format(now,"yyyy/mm/dd") or cint(agstrTblData(53,aplngIdx)) <> 0 _
					or cint(agstrTblData(54,aplngIdx)) = 0 or cstr(agstrTblData(42,aplngIdx)) < Format(now,"yyyy/mm/dd")  then
					agstrROWCOLOR(aplngIdx) = "whitesmoke"
				end if
				
				'取扱終了日が過ぎている場合は灰色
				if cstr(agstrTblData(42,aplngIdx)) < Format(now,"yyyy/mm/dd") then
					agstrROWCOLOR(aplngIdx) = "DarkGray"
				end if

			end if
			
			'企業CD
			apstrPara1 = "'" & aglngKigyoCd & "'"
			'食材CD
			apstrPara2 = "'" & agstrTblData(1,aplngIdx) & "'"
			'仕入先CD
			apstrPara3 = "'" & agstrTblData(3,aplngIdx) & "'"
			'業者食材CD
			apstrPara4 = "'" & agstrTblData(19,aplngIdx) & "'"
			'食材ID
			apstrPara5 = "'" & agstrTblData(37,aplngIdx) & "'"
			'企業食材一覧からは区分1に固定
			if apstrPara6 < 4 then
				apstrlinkHtml_H = "<A>"
			else
				'半製品区分
				if agstrTblData(12,aplngIdx) = "0" then'食材
					apstrlinkHtml_H = "<A href=javascript:parent.fraTitle.asCloseWin();parent.fraCommand.afWindowChk();parent.fraTitle.asOpenWin_Syonin(" & apstrPara1 & "," & apstrPara2 & "," & apstrPara3 & "," & apstrPara4 & "," & apstrPara5 & "," & apstrPara6 & ");>"
				else'半製品
					agstrTblData(4,aplngIdx) = ""
					apstrlinkHtml_H = "<A href=javascript:parent.fraTitle.asCloseWin();parent.fraCommand.afWindowChk();parent.fraCommand.afOpenKSTWindow(" & apstrPara1 & "," & apstrPara2 & ",1);>"
				end if
			end if
%>
			<tr id="trDataRow<%=aplngIdx %>" height=22px>
				
				<td NOWRAP width="5%" ALIGN="center" bgcolor="<%=agstrROWCOLOR(aplngIdx)%>"><font id="fntSyonin<%=aplngIdx %>"><% = cfSetSpace(apstrSyonin) %></font></td>
				<td NOWRAP width="19%" ALIGN="right" bgcolor="<%=agstrROWCOLOR(aplngIdx)%>">
					<%=apstrlinkHtml_H%>
					<font id="fntShokuzaiCd<%=aplngIdx %>"><% = cfSetSpace(agstrTblData(1,aplngIdx)) %></font>
					</A></td>
				<td NOWRAP width="51%" ALIGN="left" bgcolor="<%=agstrROWCOLOR(aplngIdx)%>">
					<%=apstrlinkHtml_H%>
					<font id="fntShokuzaiNm<%=aplngIdx %>"><% = cfSetSpace(agstrTblData(2,aplngIdx)) %></font>
					</A></td>
				<td NOWRAP width="25%" ALIGN="left" bgcolor="<%=agstrROWCOLOR(aplngIdx)%>">
					<font id="fntShiiresakiNm<%=aplngIdx %>"><% = cfSetSpace(agstrTblData(4,aplngIdx)) %></font>
					<INPUT type="hidden" name="hidShokuzaiCd<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(1,aplngIdx)) %>">
					<INPUT type="hidden" name="hidShokuzaiNm<%=aplngIdx %>" value="<%= cfSetSpace(agstrTblData(2,aplngIdx)) %>">
				</td>
			</tr>
<%		next%>
	</table></div></td></form>

<%
	'画面右側のHTML作成
	call asListHTML_right
end sub
%>

<%
Sub asListHTML_right()
'************************************************************************
'*  関数名　　: Sub asListHTML_right() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/09 Ver 001 版数を001とする  by 中本
'*          　: 2005/02/22 Rev 5.2.16 配送区分等の追加　by Motono 
'*          　: 2005/08/17 Rev5.8.17 表示項目に単価適用区分を追加 by 安倍
'************************************************************************
	Dim aplngIdx			'ループカウンタ
	Dim apstrEigyoshoNm		'営業所名

	Dim apstrGyousyaCd			'業者CD
	Dim apstrHonbuTanka_New		'本部新売価
	Dim apstrTenpoTanka_New		'店舗新売価
	Dim apstrNewTankaKaishibi	'新単価開始日
	Dim apstrHonbuTanka_Old		'本部旧売価
	Dim apstrTenpoTanka_Old		'店舗旧売価
	Dim apstrG_SyokuzaiCd		'業者食材CD
	Dim apstrG_HonbuTanka_New	'業者本部新売価
	Dim apstrG_TenpoTanka_New	'業者店舗新売価
	Dim apstrG_NewTankaKaishibi	'業者新単価開始日
	Dim apstrG_HonbuTanka_Old	'業者本部旧売価	
	Dim apstrG_TenpoTanka_Old	'業者店舗旧売価
	Dim apstrG_SyokuzaiNm		'業者食材名称
	Dim apstrG_SyokuzaiNm_Kana	'業者食材ｶﾅ名称
	Dim apstrHonbuIrisu			'本部入数
	Dim apstrHurikaeTanka		'振替単価
	Dim apstrHanseihinKbnNm		'半製品区分名
	Dim apstrHanseihinGenka		'半製品原価
	Dim apstrShiireKbnNm		'仕入区分名
	Dim apstrKeihiKbnNm			'経費区分名
	Dim apstrToriEndDay			'取扱終了日
'∞∞∞ 項目追加 05/02/21 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	Dim apstrHurikaeDate		'新振替単価開始日
	Dim apstrHurikaeKbn			'振替単価適用区分
	Dim apstrNewHurikaeKbn		'新振替単価適用区分
	Dim apstrNewHurikaeTanka	'新振替単価
	Dim apstrHaisouKbn			'配送区分
'∞∞∞ 項目追加 05/02/21 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	Dim apstrShinKbn
	Dim apstrGenKbn
%>
	<!--明細-->
	<td>
	<div id="Layer_Right" style="position:absolute; width:100%; height:100%; overflow: auto;z-index:1; left: 535px; top: 0px;">
	<table>
	<tr height=31px>
			<td width=50 height=26px >　　</td>	
			<td width=20  NOWRAP height=26px align=center bgcolor=Khaki>　</td>
			<td width=50  NOWRAP height=26px align=center>通常</td>
<td width=10 height=26px >　　</td>
			<td width=20  NOWRAP height=26px align=center bgcolor="<% = MASTER_TABLE_FIELD %>">　</td>
			<td width=70  NOWRAP height=26px align=center >未承認</td>
<td width=10 height=26px >　　</td>
			<td width=20  NOWRAP height=26px align=center bgcolor=DarkGray>　</td>
			<td width=90  NOWRAP height=26px align=center >使用不可</td>
<td width=10 height=26px >　　</td>
			<td width=20 style="border: 1px solid DarkGray;" NOWRAP height=26px align=center bgcolor=whitesmoke>　</td>
			<td width=110  NOWRAP height=26px align=center >全店未使用</td>
<td width=10 height=26px >　　</td>
			<td width=20  NOWRAP height=26px align=center bgcolor="<% = MASTER_TABLE_SUBFIELD %>">　</td>
<td width=10 height=26px >　　</td>
			<td width=140 NOWRAP height=26px align=center >業者との単価アンマッチ</td>
	<td></td></tr></table>
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<!--ﾍｯﾀﾞｰ部-->
		<tr height=22px>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="50px" ><font color="white">企相場</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="50px" ><font color="white">業相場</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">本部単価</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">店舗単価</font></TD>
<!-- add-sta 2005/08/17 by H.Abe Rev5.8.17 -->
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="140px"><font color="white">店舗単価適用区分</font></TD>
<!-- add-end 2005/08/17 by H.Abe Rev5.8.17 -->
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="80px"><font color="white">新単価開始日</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">新本部単価</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">新店舗単価</font></TD>
<!-- add-sta 2005/08/17 by H.Abe Rev5.8.17 -->
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="150px"><font color="white">店舗新単価適用区分</font></TD>
<!-- add-end 2005/08/17 by H.Abe Rev5.8.17 -->

			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="80px"><font color="white">業者本部単価</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="80px"><font color="white">業者店舗単価</font></TD>
<!-- add-sta 2005/08/17 by H.Abe Rev5.8.17 -->
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="160px"><font color="white">業者店舗単価適用区分</font></TD>
<!-- add-end 2005/08/17 by H.Abe Rev5.8.17 -->
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="110px"><font color="white">業者新単価開始日</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="100px"><font color="white">業者新本部単価</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="100px"><font color="white">業者新店舗単価</font></TD>
<!-- add-sta 2005/08/17 by H.Abe Rev5.8.17 -->
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="170px"><font color="white">業者店舗新単価適用区分</font></TD>
<!-- add-end 2005/08/17 by H.Abe Rev5.8.17 -->
			
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="130px"><font color="white">大分類</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="130px"><font color="white">中分類</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="90px"><font color="white">取扱終了日</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="130px"><font color="white">配送部門</font></TD>
			
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="80px"><font color="white">本部在庫単位</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="80px"><font color="white">本部発注単位</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">本部入数</font></TD>
<%'∞∞∞ 項目追加 05/02/21 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="130px"><font color="white">新振替単価開始日</font></TD>
<%'∞∞∞ 項目追加 05/02/21 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">振替単価</font></TD>
<%'∞∞∞ 項目追加 05/02/21 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="130px"><font color="white">振替単価適用区分</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">新振替単価</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="130px"><font color="white">新振替単価適用区分</font></TD>
<%'∞∞∞ 項目追加 05/02/21 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">半製品区分</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">半製品原価</font></TD>

			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">仕入区分</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">経費区分</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">調理単位</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">調理倍率</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="70px"><font color="white">廃棄率</font></TD>
			<TD align=center bgColor="<% = MASTER_TABLE_TITLE %>" NOWRAP width="130px"><font color="white">棚番</font></TD>
		</tr>
<%		for aplngIdx = 0 to ubound(agstrTblData,2)
			'業者CD
			if isnull(agstrTblData(3,aplngIdx)) = true or agstrTblData(3,aplngIdx) = "" then
				apstrGyousyaCd = cfSetSpace(agstrTblData(3,aplngIdx))
			else
				apstrGyousyaCd = agstrTblData(3,aplngIdx)
			end if
			
			'新単価開始日
			if isnull(agstrTblData(7,aplngIdx)) = true or agstrTblData(7,aplngIdx) = "" or agstrTblData(7,aplngIdx) = "9999/99/99" then
				apstrNewTankaKaishibi = "　"
				apstrHonbuTanka_New = "　"
				apstrTenpoTanka_New = "　"
			else
				apstrNewTankaKaishibi = agstrTblData(7,aplngIdx)
				'本部新売価
				if isnull(agstrTblData(5,aplngIdx)) = true or agstrTblData(5,aplngIdx) = "" then
					apstrHonbuTanka_New = cfSetSpace(agstrTblData(5,aplngIdx))
				else
					apstrHonbuTanka_New = FormatNumber(agstrTblData(5,aplngIdx),2,,-1)
				end if
				'店舗新売価
				if isnull(agstrTblData(6,aplngIdx)) = true or agstrTblData(6,aplngIdx) = "" then
					apstrTenpoTanka_New = cfSetSpace(agstrTblData(6,aplngIdx))
				else
'' upd-sta 2005/08/17 by H.Abe Rev5.8.17
					apstrTenpoTanka_New = FormatNumber(afCalcTanka_HTML(agstrTblData(5,aplngIdx),agstrTblData(6,aplngIdx),agstrTblData(51,aplngIdx)),2,,-1)
''					apstrTenpoTanka_New = FormatNumber(agstrTblData(6,aplngIdx),2,,-1)
'' upd-end 2005/08/17 by H.Abe Rev5.8.17
				end if
			end if
			'本部旧売価
			if isnull(agstrTblData(8,aplngIdx)) = true or agstrTblData(8,aplngIdx) = "" then
				apstrHonbuTanka_Old = cfSetSpace(agstrTblData(8,aplngIdx))
			else
				apstrHonbuTanka_Old = FormatNumber(agstrTblData(8,aplngIdx),2,,-1)
			end if
			'店舗旧売価
			if isnull(agstrTblData(9,aplngIdx)) = true or agstrTblData(9,aplngIdx) = "" then
				apstrTenpoTanka_Old = cfSetSpace(agstrTblData(9,aplngIdx))
			else
'' upd-sta 2005/08/17 by H.Abe Rev5.8.17
				apstrTenpoTanka_Old = FormatNumber(afCalcTanka_HTML(agstrTblData(8,aplngIdx),agstrTblData(9,aplngIdx),agstrTblData(50,aplngIdx)),2,,-1)
''				apstrTenpoTanka_Old = FormatNumber(agstrTblData(9,aplngIdx),2,,-1)
'' upd-end 2005/08/17 by H.Abe Rev5.8.17
			end if
			'業者食材CD
			if isnull(agstrTblData(19,aplngIdx)) = true or agstrTblData(19,aplngIdx) = "" then
				apstrG_SyokuzaiCd = cfSetSpace(agstrTblData(19,aplngIdx))
			else
				apstrG_SyokuzaiCd = agstrTblData(19,aplngIdx)
			end if
			
			
			'業者新単価開始日
			if isnull(agstrTblData(22,aplngIdx)) = true or agstrTblData(22,aplngIdx) = "" or agstrTblData(22,aplngIdx) = "9999/99/99" then
				apstrG_NewTankaKaishibi = "　"
				apstrG_HonbuTanka_New = "　"
				apstrG_TenpoTanka_New = "　"
			else
				apstrG_NewTankaKaishibi = agstrTblData(22,aplngIdx)
				'業者本部新売価
				if isnull(agstrTblData(20,aplngIdx)) = true or agstrTblData(20,aplngIdx) = "" then
					apstrG_HonbuTanka_New = cfSetSpace(agstrTblData(20,aplngIdx))
				else
					apstrG_HonbuTanka_New = FormatNumber(agstrTblData(20,aplngIdx),2,,-1)
				end if
				'業者店舗新売価
				if isnull(agstrTblData(21,aplngIdx)) = true or agstrTblData(21,aplngIdx) = "" then
					apstrG_TenpoTanka_New = cfSetSpace(agstrTblData(21,aplngIdx))
				else
'' upd-sta 2005/08/17 by H.Abe Rev5.8.17
					apstrG_TenpoTanka_New = FormatNumber(afCalcTanka_HTML(agstrTblData(20,aplngIdx),agstrTblData(21,aplngIdx),agstrTblData(49,aplngIdx)),2,,-1)
''					apstrG_TenpoTanka_New = FormatNumber(agstrTblData(21,aplngIdx),2,,-1)
'' upd-end 2005/08/17 by H.Abe Rev5.8.17
				end if
			end if
			
			'業者本部旧売価
			if isnull(agstrTblData(23,aplngIdx)) = true or agstrTblData(23,aplngIdx) = "" then
				apstrG_HonbuTanka_Old = cfSetSpace(agstrTblData(23,aplngIdx))
			else
				apstrG_HonbuTanka_Old = FormatNumber(agstrTblData(23,aplngIdx),2,,-1)
			end if
			'業者店舗旧売価
			if isnull(agstrTblData(24,aplngIdx)) = true or agstrTblData(24,aplngIdx) = "" then
				apstrG_TenpoTanka_Old = cfSetSpace(agstrTblData(24,aplngIdx))
			else
'' upd-sta 2005/08/17 by H.Abe Rev5.8.17
				apstrG_TenpoTanka_Old = FormatNumber(afCalcTanka_HTML(agstrTblData(23,aplngIdx),agstrTblData(24,aplngIdx),agstrTblData(48,aplngIdx)),2,,-1)
''				apstrG_TenpoTanka_Old = FormatNumber(agstrTblData(24,aplngIdx),2,,-1)
'' upd-end 2005/08/17 by H.Abe Rev5.8.17
			end if
			'業者食材名称
			if isnull(agstrTblData(25,aplngIdx)) = true or agstrTblData(25,aplngIdx) = "" then
				apstrG_SyokuzaiNm = cfSetSpace(agstrTblData(25,aplngIdx))
			else
				apstrG_SyokuzaiNm = agstrTblData(25,aplngIdx)
			end if
			'業者食材ｶﾅ名称
			if isnull(agstrTblData(26,aplngIdx)) = true or agstrTblData(26,aplngIdx) = "" then
				apstrG_SyokuzaiNm_Kana = cfSetSpace(agstrTblData(26,aplngIdx))
			else
				apstrG_SyokuzaiNm_Kana = agstrTblData(26,aplngIdx)
			end if
			'仕入区分名
			if agstrTblData(13,aplngIdx) = "0" then	'仕入
				apstrShiireKbnNm = "仕入"
			else
				apstrShiireKbnNm = "本部出庫"
			end if
			'経費区分名
			if agstrTblData(14,aplngIdx) = "0" then	'仕入
				apstrKeihiKbnNm = "仕入"
			else
				apstrKeihiKbnNm = "消耗品"
			end if
			'相場品区分
			select case agstrTblData(35,aplngIdx)
			case "相場品(通常)"
				apstrGenKbn = "通相"
			case "相場品"
				apstrGenKbn = "相場"
			case "通常品"
				apstrGenKbn = "通常"
			end select
			'業者相場品区分
			select case agstrTblData(36,aplngIdx)
			case "相場品(通常)"
				apstrShinKbn = "通相"
			case "相場品"
				apstrShinKbn = "相場"
			case "通常品"
				apstrShinKbn = "通常"
			end select
			'半製品区分名
			if agstrTblData(12,aplngIdx) = "0" then	'食材
				apstrHanseihinKbnNm = "食材"
				apstrHanseihinGenka = "　"
			else
				apstrHanseihinKbnNm = "半製品"
				apstrHanseihinGenka = FormatNumber(agstrTblData(31,aplngIdx),2,,-1)
				agstrTblData(35,aplngIdx) = "　"
				agstrTblData(36,aplngIdx) = "　"
			end if
			
			'配送部門が無い場合は空白表示
			if agstrTblData(41,aplngIdx) = "" or isnull(agstrTblData(41,aplngIdx)) then
				agstrTblData(27,aplngIdx) = ""
				agstrTblData(28,aplngIdx) = ""
				apstrHonbuIrisu = ""
				apstrHurikaeTanka = ""
'∞∞∞ 項目追加 05/02/21 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
				apstrHurikaeDate = "&nbsp;"
				apstrHurikaeKbn = "&nbsp;"
				apstrNewHurikaeKbn = "&nbsp;"
				apstrNewHurikaeTanka = "&nbsp;"
'∞∞∞ 項目追加 05/02/21 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
			else
				'本部入数
				if isnull(agstrTblData(29,aplngIdx)) = true or agstrTblData(29,aplngIdx) = "" then
					apstrHonbuIrisu = cfSetSpace(agstrTblData(29,aplngIdx))
				else
					apstrHonbuIrisu = FormatNumber(agstrTblData(29,aplngIdx),3,,-1)
				end if
				'新振替単価開始日
				if cstr(agstrTblData(43,aplngIdx))="9999/99/99" then
					apstrHurikaeDate = "&nbsp;"
				else
					apstrHurikaeDate = agstrTblData(43,aplngIdx)
				end if
				'振替単価
				if isnull(agstrTblData(30,aplngIdx)) = true or agstrTblData(30,aplngIdx) = "" then
					apstrHurikaeTanka = cfSetSpace(agstrTblData(30,aplngIdx))
				else
					apstrHurikaeTanka = FormatNumber(agstrTblData(30,aplngIdx),2,,-1)
				end if
				'振替単価適用区分
				select case cint(agstrTblData(44,aplngIdx))
				case 0
					apstrHurikaeKbn = "UP率(%)"
				case 1
					apstrHurikaeKbn = "UP金額"
				case 2
					apstrHurikaeKbn = "固定金額"
				end select
				'新振替単価
				if isnull(agstrTblData(45,aplngIdx)) = true or agstrTblData(45,aplngIdx) = "" then
					apstrNewHurikaeTanka = cfSetSpace(agstrTblData(45,aplngIdx))
				else
					apstrNewHurikaeTanka = FormatNumber(agstrTblData(45,aplngIdx),2,,-1)
				end if
				'新振替単価適用区分
				select case cint(agstrTblData(46,aplngIdx))
				case 0
					apstrNewHurikaeKbn = "UP率(%)"
				case 1
					apstrNewHurikaeKbn = "UP金額"
				case 2
					apstrNewHurikaeKbn = "固定金額"
				end select
			end if
			'取扱終了日
			if cstr(agstrTblData(42,aplngIdx))="9999/99/99" then
				apstrToriEndDay = "&nbsp;"
			else
				apstrToriEndDay = agstrTblData(42,aplngIdx)
			end if
%>
			<tr id="trDataRow<%=aplngIdx %>" height=22px>
				<%if agstrTblData(35,aplngIdx) = agstrTblData(36,aplngIdx) then%>
				<td NOWRAP ALIGN="left" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>" colspan=2><font id="fntKbn<%=aplngIdx %>"><% = cfSetSpace(agstrTblData(35,aplngIdx)) %></font></td>
				<%else%>
				<td NOWRAP ALIGN="left" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntKbn<%=aplngIdx %>"><%=apstrGenKbn%></font></td>
				<td NOWRAP ALIGN="left" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntGKbn<%=aplngIdx %>"><%=apstrShinKbn%></font></td>
				<%end if%>
				<td NOWRAP ALIGN="right" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntHonbuTanka<%=aplngIdx %>"><% = apstrHonbuTanka_Old %></font></td>
				<td NOWRAP ALIGN="right" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntTenpoTanka<%=aplngIdx %>"><% = apstrTenpoTanka_Old %></font></td>
<!-- add-sta 2005/08/17 by H.Abe Rev5.8.17 -->
				<td nowrap align="right" bgcolor="<%= agstrROWCOLOR(aplngIdx)%>">
					<font id="fntOldTenpoTankaKbn<%=aplngIdx%>">
					<% Call asCreateTekiyouKbn_HTML(agstrTblData(9,aplngIdx),agstrTblData(50,aplngIdx))%>
					</font>
				</td>
<!-- add-end 2005/08/17 by H.Abe Rev5.8.17 -->
				<td NOWRAP ALIGN="center" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntShinTankaKaishi<%=aplngIdx %>"><%=apstrNewTankaKaishibi%></font></td>
				<td NOWRAP ALIGN="right" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntHonbuTanka_New<%=aplngIdx %>"><% = apstrHonbuTanka_New %></font></td>
				<td NOWRAP ALIGN="right" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntTenpoTanka_New<%=aplngIdx %>"><% = apstrTenpoTanka_New %></font></td>
<!-- add-sta 2005/08/17 by H.Abe Rev5.8.17 -->
				<td nowrap align="right" bgcolor="<%= agstrROWCOLOR(aplngIdx)%>">
					<font id="fntNewTenpoTankaKbn<%=aplngIdx%>">
					<% Call asCreateTekiyouKbn_HTML(agstrTblData(6,aplngIdx),agstrTblData(51,aplngIdx))%>
					</font>
				</td>
<!-- add-end 2005/08/17 by H.Abe Rev5.8.17 -->
				<td NOWRAP ALIGN="right" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntHonbuTanka<%=aplngIdx %>"><% = apstrG_HonbuTanka_Old %></font></td>
				<td NOWRAP ALIGN="right" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntTenpoTanka<%=aplngIdx %>"><% = apstrG_TenpoTanka_Old %></font></td>
<!-- add-sta 2005/08/17 by H.Abe Rev5.8.17 -->
				<td nowrap align="right" bgcolor="<%= agstrROWCOLOR(aplngIdx)%>">
					<font id="fntOldTankaKbn<%=aplngIdx%>">
					<% Call asCreateTekiyouKbn_HTML(agstrTblData(24,aplngIdx),agstrTblData(48,aplngIdx))%>
					</font>
				</td>
<!-- add-end 2005/08/17 by H.Abe Rev5.8.17 -->
				<td NOWRAP ALIGN="center" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntShinTankaKaishi<%=aplngIdx %>"><%=apstrG_NewTankaKaishibi%></font></td>
				<td NOWRAP ALIGN="right" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntHonbuTanka_New<%=aplngIdx %>"><% = apstrG_HonbuTanka_New %></font></td>
				<td NOWRAP ALIGN="right" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntTenpoTanka_New<%=aplngIdx %>"><% = apstrG_TenpoTanka_New %></font></td>
<!-- add-sta 2005/08/17 by H.Abe Rev5.8.17 -->
				<td nowrap align="right" bgcolor="<%= agstrROWCOLOR(aplngIdx)%>">
					<font id="fntNewTankaKbn<%=aplngIdx%>">
					<% Call asCreateTekiyouKbn_HTML(agstrTblData(21,aplngIdx),agstrTblData(49,aplngIdx))%>
					</font>
				</td>
<!-- add-end 2005/08/17 by H.Abe Rev5.8.17 -->

				<td NOWRAP ALIGN="left" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntDaibunruiNm<%=aplngIdx %>"><% = cfSetSpace(agstrTblData(10,aplngIdx)) %></font></td>
				<td NOWRAP ALIGN="left" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntChubunruiNm<%=aplngIdx %>"><% = cfSetSpace(agstrTblData(11,aplngIdx)) %></font></td>
				<td NOWRAP ALIGN="center" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntToriEndDay<%=aplngIdx %>"><%=apstrToriEndDay%></font></td>

				<td NOWRAP ALIGN="left" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntHaisobmnNm<%=aplngIdx %>"><% = cfSetSpace(agstrTblData(41,aplngIdx)) %></font></td>
				<td NOWRAP ALIGN="left" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntH_ZaikoTaniNm<%=aplngIdx %>"><% = cfSetSpace(agstrTblData(27,aplngIdx)) %></font></td>
				<td NOWRAP ALIGN="left" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntH_HaccyuTaniNm<%=aplngIdx %>"><% = cfSetSpace(agstrTblData(28,aplngIdx)) %></font></td>
				<td NOWRAP ALIGN="right" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntH_Irisu<%=aplngIdx %>"><% = cfSetSpace(apstrHonbuIrisu) %></font></td>

<%'∞∞∞ 項目追加 05/02/21 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
				<td NOWRAP ALIGN="center" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntHurikaeDate<%=aplngIdx %>"><%=apstrHurikaeDate%></font></td>
<%'∞∞∞ 項目追加 05/02/21 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
				<td NOWRAP ALIGN="right" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntFurikaeTanka<%=aplngIdx %>"><% = cfSetSpace(apstrHurikaeTanka) %></font></td>
<%'∞∞∞ 項目追加 05/02/21 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
				<td NOWRAP ALIGN="center" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntHurikaeKbn<%=aplngIdx %>"><%=apstrHurikaeKbn%></font></td>
				<td NOWRAP ALIGN="right" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntNewHurikaeTanka<%=aplngIdx %>"><%=cfSetSpace(apstrNewHurikaeTanka)%></font></td>
				<td NOWRAP ALIGN="center" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntNewHurikaeKbn<%=aplngIdx %>"><%=apstrNewHurikaeKbn%></font></td>
<%'∞∞∞ 項目追加 05/02/21 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
				<td NOWRAP ALIGN="left" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntHanseihinKbnNm<%=aplngIdx %>"><%=apstrHanseihinKbnNm%></font></td>
				<td NOWRAP ALIGN="right" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><%=apstrHanseihinGenka%></font></td>
				
				<td NOWRAP ALIGN="left" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntShiireKbn<%=aplngIdx %>"><%=apstrShiireKbnNm%></font></td>
				<td NOWRAP ALIGN="left" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntKeihiKbn<%=aplngIdx %>"><%=apstrKeihiKbnNm%></font></td>
				<td NOWRAP ALIGN="left" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntCyoriTaniNm<%=aplngIdx %>"><% = cfSetSpace(agstrTblData(15,aplngIdx)) %></font></td>
				<td NOWRAP ALIGN="right" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntCyoriRitsu<%=aplngIdx %>"><% = FormatNumber(agstrTblData(16,aplngIdx),3,,-1) %></font></td>
				<td NOWRAP ALIGN="right" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntHaikiRitsu<%=aplngIdx %>"><% = FormatNumber(agstrTblData(17,aplngIdx),1,,-1) %></font></td>
				<td NOWRAP ALIGN="left" bgcolor="<% = agstrROWCOLOR(aplngIdx) %>"><font id="fntTanabanNm<%=aplngIdx %>"><% = cfSetSpace(agstrTblData(18,aplngIdx)) %></font></td>
			</tr>
<%		next%>
	</table></div>
	</td></tr></table>
<%
end sub
%>

<%
Sub asErrorHTML(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/21 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrErrorMsg		'エラーメッセージ

	'HTML作成
	if apintErrorNumber = SQL_DATA_NONE then
		apstrErrorMsg = "検索データはありませんでした"
	else
		apstrErrorMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end if
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</head>	

	<body onload="CommandRedrawNone();ajPrevOK();">
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong><%=apstrErrorMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
<%
end sub

Sub asMakeSql
'************************************************************************
'*  関数名　　: asMakeSql 
'*  版数　　　: 001
'*  機能概要　: 検索条件文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/14 Ver 001 版数を001とする  by 宮城
'*  　　　　　: 2005/02/22 Ver 002 配送区分等の追加　by Motono 
'*  　　　　　: 2005/07/29 Ver 003 UL/DL改変(配送部門・配送パターン・店舗単価適用区分)対応　by toho大森
'*  　　　　　: 2005/08/17 Rev5.8.17 表示項目に単価適用区分を追加 by 安倍
'*  　　　　　: 2010/11/25 Rev10.11.25 全店未使用SQLの追加 by 東嶋
'*　      　　: 2013/02/08 Rev 13.2.8  項目『自社管理項目』追加 by 渡邉
'*　      　　: 2013/05/21 Rev 13.5.21  項目『管理対象区分』『新半製品開始日』『新半製品原価』追加 by 佐藤
'************************************************************************
Dim apstrSysDate
	
	'システム日付取得
	apstrSysDate = left(cfSetDatetime(),10)
	
	'SQL文作成
	xStr = ""
	If Request("DownLoadFlg")="1" Then
		xStr = xStr & "SELECT 企業CD"	'0
		xStr = xStr & ", 企業食材CD"	
		xStr = xStr & ", 企業食材名称"
		xStr = xStr & ", 企業食材ｶﾅ名称"
		xStr = xStr & ", 半製品区分"
		xStr = xStr & ", 大分類CD"	'5
		xStr = xStr & ", 大分類名称"
		xStr = xStr & ", 中分類CD"
		xStr = xStr & ", 中分類名称"
		xStr = xStr & ", 業者CD"
		xStr = xStr & ", 業者名称"	'10
		xStr = xStr & ", 業者食材CD"
		xStr = xStr & ", 業者食材名称"
		xStr = xStr & ", 業者食材ｶﾅ名称"
		xStr = xStr & ", 規格"
		xStr = xStr & ", 規格ｶﾅ名称"	'15
		xStr = xStr & ", 取扱開始日"
		xStr = xStr & ", 取扱終了日"
		xStr = xStr & ", 本部旧売価"
		xStr = xStr & ", 店舗旧売価"
		xStr = xStr & ", 店舗旧単価適用区分"	'20
		xStr = xStr & ", 新単価開始日"
		xStr = xStr & ", 本部新売価"
		xStr = xStr & ", 店舗新売価"
		xStr = xStr & ", 店舗新単価適用区分"
		xStr = xStr & ", 単価単位"	'25
		xStr = xStr & ", 単価単位名称"
		xStr = xStr & ", 発注入数"
		xStr = xStr & ", 発注単位"
		xStr = xStr & ", 発注単位名称"
		xStr = xStr & ", 消費税区分"	'30
		xStr = xStr & ", 発注区分"
		xStr = xStr & ", 物流区分"
		xStr = xStr & ", 諸口区分"
		xStr = xStr & ", 相場品区分"
		xStr = xStr & ", 配送ﾊﾟﾀｰﾝCD"	'35
		xStr = xStr & ", 配送区分"
		xStr = xStr & ", 配送部門CD"
		xStr = xStr & ", 配送部門名称"
		xStr = xStr & ", 調理単位CD"
		xStr = xStr & ", 調理単位名称"	'40
		xStr = xStr & ", 調理倍率"
		xStr = xStr & ", 廃棄率"
		xStr = xStr & ", 仕入区分"
		xStr = xStr & ", 経費区分"
		xStr = xStr & ", 棚番CD"	'45
		xStr = xStr & ", 棚番名称"
		xStr = xStr & ", 本部在庫単位"
		xStr = xStr & ", 本部在庫単位名称"
		xStr = xStr & ", 本部発注単位"
		xStr = xStr & ", 本部発注単位名称"	'50
		xStr = xStr & ", 本部入数"
		xStr = xStr & ", 新振替単価開始日"
		xStr = xStr & ", 振替単価適用区分"
		xStr = xStr & ", 振替単価"
		xStr = xStr & ", 新振替単価適用区分"	'55
		xStr = xStr & ", 新振替単価"
		xStr = xStr & ", 半製品原価"
		xStr = xStr & ", 本部配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & ", 業者本部旧売価"
		xStr = xStr & ", 業者店舗旧売価"	'60
		xStr = xStr & ", 業者店舗旧単価適用区分"
		xStr = xStr & ", 業者新単価開始日"
		xStr = xStr & ", 業者本部新売価"
		xStr = xStr & ", 業者店舗新売価"
		xStr = xStr & ", 業者店舗新単価適用区分"	'70
		xStr = xStr & ", 業者単価単位"
		xStr = xStr & ", 業者発注入数"
		xStr = xStr & ", 業者発注単位"
		xStr = xStr & ", 業者消費税区分"
		xStr = xStr & ", 業者発注区分"	'75
		xStr = xStr & ", 業者物流区分"
		xStr = xStr & ", 業者相場品区分"
		'食材特殊フォーマット使用フラグが立っている場合は「自社管理項目・商品区分」出力
		if apintTokusyuFlg = 1 then	
			xStr = xStr & ", 商品区分"
			xStr = xStr & ", 自社管理項目"
		end if
		
		'2013/05/21 add sato
		if apintTokusyuFlg = 2 then	
			xStr = xStr & ", 商品区分"
			xStr = xStr & ", 自社管理項目"
			xStr = xStr & ", ロス管理対象区分"
			xStr = xStr & ", 新半製品開始日"
			xStr = xStr & ", 新半製品原価"
		end if
		
	Else
		xStr = xStr & "SELECT 企業CD"	'0
		xStr = xStr & ", 企業食材CD"	
		xStr = xStr & ", SubString(Convert(text,企業食材名称),1,44)"
		xStr = xStr & ", 業者CD"
		xStr = xStr & ", SubString(Convert(text,業者名称),1,20)"
		xStr = xStr & ", 本部新売価"	'5
		xStr = xStr & ", 店舗新売価"
		xStr = xStr & ", 新単価開始日"
		xStr = xStr & ", 本部旧売価"
		xStr = xStr & ", 店舗旧売価" 
		xStr = xStr & ", 大分類名称"	'10
		xStr = xStr & ", 中分類名称"
		xStr = xStr & ", 半製品区分"
		xStr = xStr & ", 仕入区分"
		xStr = xStr & ", 経費区分"
		xStr = xStr & ", 調理単位名称"	'15
		xStr = xStr & ", 調理倍率" 
		xStr = xStr & ", 廃棄率"
		xStr = xStr & ", 棚番名称"
		xStr = xStr & ", 業者食材CD "
		xStr = xStr & ", 業者本部新売価"	'20
		xStr = xStr & ", 業者店舗新売価"
		xStr = xStr & ", 業者新単価開始日"
		xStr = xStr & ", 業者本部旧売価"
		xStr = xStr & ", 業者店舗旧売価 " 
		xStr = xStr & ", 業者食材名称"	'25
		xStr = xStr & ", 業者食材ｶﾅ名称"
		xStr = xStr & ", 本部在庫単位名称"
		xStr = xStr & ", 本部発注単位名称"
		xStr = xStr & ", 本部入数" 
		xStr = xStr & ", 振替単価"	'30
		xStr = xStr & ", 半製品原価"
		xStr = xStr & ", 登録日付"
		xStr = xStr & ", 修正日付"
		xStr = xStr & ", 企業反映日付"
		xStr = xStr & ", CASE WHEN 諸口区分=1 THEN '諸口' ELSE CASE WHEN 相場品区分=1 THEN '相場品(通常)' ELSE  CASE WHEN 相場品区分=2 THEN '相場品' ELSE '通常品' END  END END "
		xStr = xStr & ", CASE WHEN 諸口区分=1 THEN '諸口' ELSE CASE WHEN 業者相場品区分=1 THEN '相場品(通常)' ELSE  CASE WHEN 業者相場品区分=2 THEN '相場品' ELSE '通常品' END  END END "
		xStr = xStr & ", 食材ID"	
		xStr = xStr & ", 使用区分"		
		xStr = xStr & ", 現使用区分"
		xStr = xStr & ", 単価ｱﾝﾏｯﾁ区分"	'40
		xStr = xStr & ", CASE WHEN 配送区分=1 THEN '店舗配送部門' ELSE 配送部門名称 END"
		xStr = xStr & ", 取扱終了日"
		xStr = xStr & ", 新振替単価開始日"
		xStr = xStr & ", 振替単価適用区分"
		xStr = xStr & ", 新振替単価"		'45
		xStr = xStr & ", 新振替単価適用区分"
		xStr = xStr & ", 配送区分"
		xStr = xStr & ", 業者店舗旧単価適用区分 "
		xStr = xStr & ", 業者店舗新単価適用区分 "
		xStr = xStr & ", 店舗旧単価適用区分 "'50
		xStr = xStr & ", 店舗新単価適用区分 "
		xStr = xStr & ", 店舗別食材終了日 "
		xStr = xStr & ", 食材設定FLG "
		xStr = xStr & ", 仕入先選択FLG "
	End If	
	'▽▽▽▽▽ FROM句 ▽▽▽▽▽
	xStr = xStr & "  FROM "
	'                     ▽▽▽▽▽▽▽ サブクエリ(TBL_食材)開始 ▽▽▽▽▽▽▽
	xStr = xStr & "       (SELECT WK_食材.*"
	xStr = xStr & "             , WK_単価単位.単位名称 AS 単価単位名称"
	xStr = xStr & "             , WK_発注単位.単位名称 AS 発注単位名称"
	xStr = xStr & "             , WK_配送部門.配送部門名称"
	xStr = xStr & "             , WK_調理単位.単位名称 AS 調理単位名称"
	xStr = xStr & "             , WK_本部在庫単位.単位名称 AS 本部在庫単位名称"
	xStr = xStr & "             , WK_本部発注単位.単位名称 AS 本部発注単位名称"
	xStr = xStr & "             , M_大分類.大分類名称"
	xStr = xStr & "             , M_中分類.中分類名称"
	xStr = xStr & "             , M_企業仕入先.仕入先略称 AS 業者名称"
	xStr = xStr & "             , M_棚番.棚番名称"
	xStr = xStr & "          FROM "
	'                             ▽▽▽▽▽▽▽ サブクエリ(WK_食材)開始 ▽▽▽▽▽▽▽
	xStr = xStr & "               (SELECT TMP_食材.*"
	xStr = xStr & "                     , CASE WHEN (    WK_メイン食材.企業CD Is Null"
	xStr = xStr & "                                  AND WK_新メイン食材.企業CD Is Null"
	xStr = xStr & "                                  AND WK_地区食材.食材ID Is Null"
	xStr = xStr & "                                  AND WK_新地区食材.食材ID Is Null"
	xStr = xStr & "                                  AND WK_店舗食材.食材ID Is Null"
	xStr = xStr & "                                  AND WK_新店舗食材.食材ID Is Null"
	xStr = xStr & "                                 )"
	xStr = xStr & "                            THEN 0 ELSE 1 END AS 使用区分"
	xStr = xStr & "                     , CASE WHEN WK_現行食材.食材ID Is Null THEN 0 ELSE 1 END AS 現使用区分"
	xStr = xStr & "                     , IsNull(店舗別終了日.店舗別食材終了日, '9999/99/99') AS 店舗別食材終了日"
	xStr = xStr & "                     , IsNull(店舗別終了日.食材設定FLG, 0) AS 食材設定FLG"
	xStr = xStr & "                     , IsNull(仕入先対象.仕入先選択FLG, 0) AS 仕入先選択FLG"
	xStr = xStr & "                  FROM "
	'                                     ▽▽▽▽▽▽▽ サブクエリ(TMP_食材)開始 ▽▽▽▽▽▽▽
	xStr = xStr & "                       (SELECT IsNull(M_企業食材.企業CD        , M_業者企業食材.企業CD) AS 企業CD"
	xStr = xStr & "                             , IsNull(M_企業食材.企業食材CD    , M_業者企業食材.企業食材CD) AS 企業食材CD"
	xStr = xStr & "                             , IsNull(M_企業食材.企業食材名称  , M_業者企業食材.企業食材名称) AS 企業食材名称"
	xStr = xStr & "                             , IsNull(M_企業食材.企業食材ｶﾅ名称, M_業者企業食材.企業食材ｶﾅ名称) AS 企業食材ｶﾅ名称"
	xStr = xStr & "                             , IsNull(M_企業食材.半製品区分    , 0) AS 半製品区分"
	xStr = xStr & "                             , M_企業食材.大分類CD"
	xStr = xStr & "                             , M_企業食材.中分類CD"
	xStr = xStr & "                             , M_業者企業食材.業者CD"
	xStr = xStr & "                             , M_業者企業食材.業者食材CD"
	xStr = xStr & "                             , M_業者企業食材.業者食材名称"
	xStr = xStr & "                             , M_業者企業食材.業者食材ｶﾅ名称"
	xStr = xStr & "                             , M_業者企業食材.規格"
	xStr = xStr & "                             , M_業者企業食材.規格ｶﾅ名称"
	xStr = xStr & "                             , M_業者企業食材.取扱開始日"
	xStr = xStr & "                             , M_業者企業食材.取扱終了日"
	xStr = xStr & "                             , M_業者企業食材.本部旧売価"
	xStr = xStr & "                             , M_業者企業食材.店舗旧売価"
	xStr = xStr & "                             , M_業者企業食材.店舗旧単価適用区分"
	xStr = xStr & "                             , M_業者企業食材.新単価開始日"
	xStr = xStr & "                             , M_業者企業食材.本部新売価"
	xStr = xStr & "                             , M_業者企業食材.店舗新売価"
	xStr = xStr & "                             , M_業者企業食材.店舗新単価適用区分"
	xStr = xStr & "                             , M_業者企業食材.単価単位"
	xStr = xStr & "                             , M_業者企業食材.発注入数"
	xStr = xStr & "                             , M_業者企業食材.発注単位"
	xStr = xStr & "                             , M_業者企業食材.消費税区分"
	xStr = xStr & "                             , M_業者企業食材.発注区分"
	xStr = xStr & "                             , M_業者企業食材.物流区分"
	xStr = xStr & "                             , M_業者企業食材.諸口区分"
	xStr = xStr & "                             , M_業者企業食材.相場品区分"
	xStr = xStr & "                             , M_業者企業食材.配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & "                             , M_企業食材.配送部門CD"
	xStr = xStr & "                             , M_企業食材.調理単位CD"
	xStr = xStr & "                             , IsNull(M_企業食材.調理倍率, 1) AS 調理倍率"
	xStr = xStr & "                             , IsNull(M_企業食材.廃棄率  , 0) AS 廃棄率"
	xStr = xStr & "                             , IsNull(M_企業食材.仕入区分, 0) AS 仕入区分"
	xStr = xStr & "                             , IsNull(M_企業食材.経費区分, 0) AS 経費区分"
	xStr = xStr & "                             , M_企業食材.棚番CD"
	xStr = xStr & "                             , M_企業食材.本部在庫単位"
	xStr = xStr & "                             , M_企業食材.本部発注単位"
	xStr = xStr & "                             , IsNull(M_企業食材.本部入数       , 0) AS 本部入数"
	xStr = xStr & "                             , IsNull(M_企業食材.振替単価       , 0) AS 振替単価"
	xStr = xStr & "                             , IsNull(M_企業食材.半製品原価     , 0) AS 半製品原価"
	xStr = xStr & "                             , IsNull(M_企業食材.本部配送ﾊﾟﾀｰﾝCD, 0) AS 本部配送ﾊﾟﾀｰﾝCD"
	xStr = xStr & "                             , M_業者企業食材.業者本部旧売価"
	xStr = xStr & "                             , M_業者企業食材.業者店舗旧売価"
	xStr = xStr & "                             , M_業者企業食材.業者店舗旧単価適用区分"
	xStr = xStr & "                             , M_業者企業食材.業者新単価開始日"
	xStr = xStr & "                             , M_業者企業食材.業者本部新売価"
	xStr = xStr & "                             , M_業者企業食材.業者店舗新売価"
	xStr = xStr & "                             , M_業者企業食材.業者店舗新単価適用区分"
	xStr = xStr & "                             , M_業者企業食材.業者単価単位"
	xStr = xStr & "                             , M_業者企業食材.業者発注入数"
	xStr = xStr & "                             , M_業者企業食材.業者発注単位"
	xStr = xStr & "                             , M_業者企業食材.業者消費税区分"
	xStr = xStr & "                             , M_業者企業食材.業者発注区分"
	xStr = xStr & "                             , M_業者企業食材.業者物流区分"
	xStr = xStr & "                             , M_業者企業食材.業者相場品区分"
	xStr = xStr & "                             , CASE WHEN (   M_業者企業食材.業者新単価開始日 <> M_業者企業食材.新単価開始日"
	xStr = xStr & "                                          OR M_業者企業食材.業者本部旧売価 <> M_業者企業食材.本部旧売価"
	xStr = xStr & "                                          OR M_業者企業食材.業者本部新売価 <> M_業者企業食材.本部新売価"
	xStr = xStr & "                                          OR M_業者企業食材.業者店舗旧単価適用区分 <> M_業者企業食材.店舗旧単価適用区分"
	xStr = xStr & "                                          OR M_業者企業食材.業者店舗新単価適用区分 <> M_業者企業食材.店舗新単価適用区分"
	xStr = xStr & "                                          OR M_業者企業食材.業者店舗旧売価 <> M_業者企業食材.店舗旧売価"
	xStr = xStr & "                                          OR M_業者企業食材.業者店舗新売価 <> M_業者企業食材.店舗新売価"
	xStr = xStr & "                                         )"
	xStr = xStr & "                                    THEN 1 ELSE 0 END AS 単価ｱﾝﾏｯﾁ区分"
	xStr = xStr & "                             , M_企業食材.新仕入先開始日"
	xStr = xStr & "                             , M_業者企業食材.登録日付"
	xStr = xStr & "                             , M_業者企業食材.修正日付"
	xStr = xStr & "                             , M_業者企業食材.企業反映日付"
	xStr = xStr & "                             , M_業者企業食材.食材ID"
	xStr = xStr & "                             , M_企業食材.新振替単価開始日"
	xStr = xStr & "                             , IsNull(M_企業食材.振替単価適用区分  , 2) AS 振替単価適用区分"
	xStr = xStr & "                             , IsNull(M_企業食材.新振替単価        , 0) AS 新振替単価"
	xStr = xStr & "                             , IsNull(M_企業食材.新振替単価適用区分, 2) AS 新振替単価適用区分"
	xStr = xStr & "                             , IsNull(M_企業食材.配送区分          , 0) AS 配送区分"
	'食材特殊フォーマット使用フラグが立っている場合は「自社管理項目・商品区分」出力
	if apintTokusyuFlg = 1 then	
		xStr = xStr & "                         , M_企業食材.商品区分"
		xStr = xStr & "                         , M_企業食材.自社管理項目"
	end if
	
	'2013/05/21 add sato
	if apintTokusyuFlg = 2 then	
		xStr = xStr & "                         , M_企業食材.商品区分"
		xStr = xStr & "                         , M_企業食材.自社管理項目"
		xStr = xStr & "                         , M_企業食材.ロス管理対象区分"
		xStr = xStr & "                         , M_企業食材.新半製品開始日"
		xStr = xStr & "                         , M_企業食材.新半製品原価"
	end if
	
	xStr = xStr & "                          FROM M_業者企業食材"
	xStr = xStr & "                          LEFT JOIN"
    xStr = xStr & "                               M_企業食材"
    xStr = xStr & "                            ON M_業者企業食材.企業CD = M_企業食材.企業CD"
    xStr = xStr & "                           AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
    xStr = xStr & "                           AND M_企業食材.半製品区分 = 0"
    xStr = xStr & "                         WHERE M_業者企業食材.企業CD = " & aglngKigyoCd
	If aglngShiiresakiCd <> "NOSELECT" then
		xStr = xStr & " AND M_業者企業食材.業者CD = " & aglngShiiresakiCd
	End If
	If aglngDaibunruiCd <> "NOSELECT" Then
		xStr = xStr & " AND M_企業食材.大分類CD = " & aglngDaibunruiCd
	End If
	If Request("txtFrom") <> "" Then
		xStr = xStr & " AND M_企業食材.企業食材CD >= '" & request("txtFrom") & "'"
	End If
	If Request("txtTo") <> "" Then
		xStr = xStr & " AND M_企業食材.企業食材CD <= '" & request("txtTo") & "'"
	End If
	If Request("txtName") <> "" Then
		xStr = xStr & " AND M_企業食材.企業食材名称 Like '%" & Request("txtName") & "%'"
	End If
	xStr = xStr & "                       ) TMP_食材 "
	'                                     △△△△△△△ サブクエリ(TMP_食材)終了 △△△△△△△
	xStr = xStr & "                  LEFT JOIN"
	xStr = xStr & "                       (SELECT CASE WHEN 新仕入先開始日 < '" & apstrSysDate & "'"
	xStr = xStr & "                                    THEN 新食材ID"
	xStr = xStr & "                                    ELSE 旧食材ID"
	xStr = xStr & "                                END AS 食材ID"
	xStr = xStr & "                          FROM M_企業食材"
	xStr = xStr & "                         WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & "                         GROUP BY"
	xStr = xStr & "                               新仕入先開始日"
	xStr = xStr & "                             , 新食材ID"
	xStr = xStr & "                             , 旧食材ID"
	xStr = xStr & "                       ) AS WK_現行食材"
	xStr = xStr & "                    ON TMP_食材.食材ID = WK_現行食材.食材ID"
	xStr = xStr & "                  LEFT JOIN"
	xStr = xStr & "                       M_企業食材 WK_メイン食材"
	xStr = xStr & "                    ON TMP_食材.企業CD = WK_メイン食材.企業CD"
	xStr = xStr & "                   AND TMP_食材.食材ID = WK_メイン食材.旧食材ID"
	xStr = xStr & "                   AND WK_メイン食材.半製品区分 = 0"
	xStr = xStr & "                  LEFT JOIN"
	xStr = xStr & "                       M_企業食材 WK_新メイン食材"
	xStr = xStr & "                    ON TMP_食材.企業CD = WK_新メイン食材.企業CD"
	xStr = xStr & "                   AND TMP_食材.食材ID = WK_新メイン食材.新食材ID"
	xStr = xStr & "                   AND IsNull(WK_新メイン食材.新食材ID, 0) <> 0"
	xStr = xStr & "                  LEFT JOIN"
	xStr = xStr & "                       (SELECT 旧食材ID AS 食材ID FROM M_食材地区単価 WHERE 企業CD=" & aglngKigyoCd & " GROUP BY 旧食材ID) AS WK_地区食材"
	xStr = xStr & "                    ON TMP_食材.食材ID = WK_地区食材.食材ID"
	xStr = xStr & "                  LEFT JOIN"
	xStr = xStr & "                       (SELECT 新食材ID AS 食材ID FROM M_食材地区単価 WHERE 企業CD=" & aglngKigyoCd & " AND IsNull(新食材ID, 0) <> 0 GROUP BY 新食材ID) AS WK_新地区食材"
	xStr = xStr & "                    ON TMP_食材.食材ID = WK_新地区食材.食材ID"
	xStr = xStr & "                  LEFT JOIN"
	xStr = xStr & "                       (SELECT 旧食材ID AS 食材ID FROM M_食材店舗単価 WHERE 企業CD=" & aglngKigyoCd & " GROUP BY 旧食材ID) AS WK_店舗食材"
	xStr = xStr & "                    ON TMP_食材.食材ID = WK_店舗食材.食材ID"
	xStr = xStr & "                  LEFT JOIN"
	xStr = xStr & "                       (SELECT 新食材ID AS 食材ID FROM M_食材店舗単価 WHERE 企業CD=" & aglngKigyoCd & " AND IsNull(新食材ID, 0) <> 0 GROUP BY 新食材ID) AS WK_新店舗食材"
	xStr = xStr & "                    ON TMP_食材.食材ID = WK_新店舗食材.食材ID"
	xStr = xStr & "                  LEFT JOIN"
	xStr = xStr & "                       (SELECT M_業者企業食材.企業CD"
	xStr = xStr & "                             , M_業者企業食材.企業食材CD"
	xStr = xStr & "                             , Max(IsNull(M_店舗仕入先選択.店舗CD, 0)) As 仕入先選択FLG"
	xStr = xStr & "                          FROM M_業者企業食材"
	xStr = xStr & "                          LEFT JOIN"
	xStr = xStr & "                               M_企業仕入先"
	xStr = xStr & "                            ON M_業者企業食材.企業CD = M_企業仕入先.企業CD"
	xStr = xStr & "                           AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD"
	xStr = xStr & "                          LEFT JOIN"
	xStr = xStr & "                               (SELECT * FROM M_店舗仕入先選択 WHERE M_店舗仕入先選択.取引終了日 >= '" & apstrSysDate & "' and M_店舗仕入先選択.店舗CD <> 0 ) AS M_店舗仕入先選択"
	xStr = xStr & "                            ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
	xStr = xStr & "                           AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
	xStr = xStr & "                         WHERE M_業者企業食材.企業CD = " & aglngKigyoCd 
	xStr = xStr & "                         GROUP BY"
	xStr = xStr & "                               M_業者企業食材.企業CD"
	xStr = xStr & "                             , M_業者企業食材.企業食材CD"
	xStr = xStr & "                       ) AS 仕入先対象 "
	xStr = xStr & "                    ON TMP_食材.企業食材CD = 仕入先対象.企業食材CD"
	xStr = xStr & "                  LEFT JOIN"
	xStr = xStr & "                       (SELECT M_業者企業食材.企業CD"
	xStr = xStr & "                             , M_業者企業食材.企業食材CD"
	xStr = xStr & "                             , Max(IsNull(M_店舗別食材終了日設定.取扱終了日_発注仕入, '9999/99/99')) AS 店舗別食材終了日"
	xStr = xStr & "                             , Min(CASE WHEN ISNULL(M_使用食材選択1.KeyCD,0) = 0 AND IsNull(M_使用食材選択2.KeyCD, 0) = 0 THEN 0 ELSE 1 END) AS 食材設定FLG"
	xStr = xStr & "                          FROM M_業者企業食材 "
	xStr = xStr & "                          LEFT JOIN"
	xStr = xStr & "                               (select * from M_店舗仕入先選択 where 店舗CD <>0 ) AS M_店舗仕入先選択"
	xStr = xStr & "                            ON M_業者企業食材.企業CD = M_店舗仕入先選択.企業CD"
	xStr = xStr & "                           AND M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD "
	xStr = xStr & "                         INNER JOIN"
 	xStr = xStr & "                               (select M_店舗.企業CD,M_店舗.店舗CD,M_店舗.業態CD,M_店舗.地区CD,M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,M_店舗詳細.ASPITﾃﾞｰﾀ終了日付 "
 	xStr = xStr & "                                  from (select * from M_店舗 where M_店舗.企業CD = " & aglngKigyoCd & ") as M_店舗 left join M_店舗詳細 on M_店舗.企業CD = M_店舗詳細.企業CD and  M_店舗.店舗CD = M_店舗詳細.店舗CD"
 	xStr = xStr & "                                  left join M_企業修正 on M_店舗.企業CD = M_企業修正.企業CD "
 	xStr = xStr & "                                 where M_店舗.企業CD = " & aglngKigyoCd 
 	xStr = xStr & "                                   AND CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
  	xStr = xStr & "                                            THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
   	xStr = xStr & "                                            ELSE '9999/99/99' END >= '" & apstrSysDate & "'"
	xStr = xStr & "                               ) AS M_店舗"
 	xStr = xStr & "                            ON M_店舗仕入先選択.企業CD = M_店舗.企業CD"
 	xStr = xStr & "                           AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD left join M_店舗別食材終了日設定 on M_店舗.企業CD = M_店舗別食材終了日設定.企業CD"
 	xStr = xStr & "                           AND M_店舗.店舗CD = M_店舗別食材終了日設定.店舗CD"
 	xStr = xStr & "                           AND M_業者企業食材.企業食材cd = M_店舗別食材終了日設定.企業食材CD"
	xStr = xStr & "                          LEFT JOIN"
	xStr = xStr & "                               M_使用食材選択"
	xStr = xStr & "                            ON M_業者企業食材.企業CD = M_使用食材選択.企業CD"
	xStr = xStr & "                           AND M_業者企業食材.企業食材CD = M_使用食材選択.企業食材CD"
	xStr = xStr & "                          LEFT JOIN"
	xStr = xStr & "                               (select * from M_使用食材選択 where 区分=1 and 企業CD = " & aglngKigyoCd & ") as M_使用食材選択1 "
	xStr = xStr & "                            ON M_業者企業食材.企業CD = M_使用食材選択1.企業CD"
	xStr = xStr & "                           AND M_業者企業食材.企業食材CD = M_使用食材選択1.企業食材CD"
	xStr = xStr & "                           AND M_店舗.店舗CD  = M_使用食材選択1.KeyCD "
	xStr = xStr & "                          LEFT JOIN"
	xStr = xStr & "                               (select * from M_使用食材選択 where 区分=0 and 企業CD = " & aglngKigyoCd & ") as M_使用食材選択2 "
	xStr = xStr & "                            ON M_業者企業食材.企業CD = M_使用食材選択2.企業CD"
	xStr = xStr & "                           AND M_業者企業食材.企業食材CD = M_使用食材選択2.企業食材CD"
	xStr = xStr & "                           AND M_店舗.業態CD = M_使用食材選択2.KeyCD "
	xstr = xstr & "                         WHERE M_業者企業食材.企業CD = " & aglngKigyoCd
	xStr = xStr & "                         GROUP BY"
	xStr = xStr & "                               M_業者企業食材.企業CD"
	xStr = xStr & "                             , M_業者企業食材.企業食材CD"
	xStr = xStr & "                       ) AS 店舗別終了日 "
	xStr = xStr & "                    ON TMP_食材.企業食材CD = 店舗別終了日.企業食材CD"
	If aglngShiiresakiCd = "NOSELECT" Then
		'半製品
		xStr = xStr & "                 UNION "
		xStr = xStr & "                SELECT M_企業食材.企業CD"
		xStr = xStr & "                     , M_企業食材.企業食材CD"
		xStr = xStr & "                     , M_企業食材.企業食材名称"
		xStr = xStr & "                     , M_企業食材.企業食材ｶﾅ名称"
		xStr = xStr & "                     , M_企業食材.半製品区分"
		xStr = xStr & "                     , M_企業食材.大分類CD"
		xStr = xStr & "                     , M_企業食材.中分類CD"
		xStr = xStr & "                     , Null 業者CD"
		xStr = xStr & "                     , Null 業者食材CD"
		xStr = xStr & "                     , Null 業者食材名称"
		xStr = xStr & "                     , Null 業者食材ｶﾅ名称"
		xStr = xStr & "                     , Null 規格"
		xStr = xStr & "                     , Null 規格ｶﾅ名称"
		xStr = xStr & "                     , '0000/00/00' 取扱開始日"
		xStr = xStr & "                     , '9999/99/99' 取扱終了日"
		xStr = xStr & "                     , Null 本部旧売価"
		xStr = xStr & "                     , Null 店舗旧売価"
		xStr = xStr & "                     , Null 店舗旧単価適用区分"
		xStr = xStr & "                     , '9999/99/99' 新単価開始日"
		xStr = xStr & "                     , Null 本部新売価"
		xStr = xStr & "                     , Null 店舗新売価"
		xStr = xStr & "                     , Null 店舗新単価適用区分"
		xStr = xStr & "                     , Null 単価単位"
		xStr = xStr & "                     , Null 発注入数"
		xStr = xStr & "                     , Null 発注単位"
		xStr = xStr & "                     , Null 消費税区分"
		xStr = xStr & "                     , Null 発注区分"
		xStr = xStr & "                     , Null 物流区分"
		xStr = xStr & "                     , Null 諸口区分"
		xStr = xStr & "                     , Null 相場品区分"
		xStr = xStr & "                     , Null 配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "                     , M_企業食材.配送部門CD"
		xStr = xStr & "                     , M_企業食材.調理単位CD"
		xStr = xStr & "                     , M_企業食材.調理倍率"
		xStr = xStr & "                     , M_企業食材.廃棄率"
		xStr = xStr & "                     , M_企業食材.仕入区分"
		xStr = xStr & "                     , M_企業食材.経費区分"
		xStr = xStr & "                     , M_企業食材.棚番CD"
		xStr = xStr & "                     , M_企業食材.本部在庫単位"
		xStr = xStr & "                     , M_企業食材.本部発注単位"
		xStr = xStr & "                     , M_企業食材.本部入数"
		xStr = xStr & "                     , M_企業食材.振替単価"
		xStr = xStr & "                     , M_企業食材.半製品原価"
		xStr = xStr & "                     , M_企業食材.本部配送ﾊﾟﾀｰﾝCD"
		xStr = xStr & "                     , Null 業者本部旧売価"
		xStr = xStr & "                     , Null 業者店舗旧売価"
		xStr = xStr & "                     , Null 業者店舗旧単価適用区分"
		xStr = xStr & "                     , '9999/99/99' 業者新単価開始日"
		xStr = xStr & "                     , Null 業者本部新売価"
		xStr = xStr & "                     , Null 業者店舗新売価"
		xStr = xStr & "                     , Null 業者店舗新単価適用区分"
		xStr = xStr & "                     , Null 業者単価単位"
		xStr = xStr & "                     , Null 業者発注入数"
		xStr = xStr & "                     , Null 業者発注単位"
		xStr = xStr & "                     , Null 業者消費税区分"
		xStr = xStr & "                     , Null 業者発注区分"
		xStr = xStr & "                     , Null 業者物流区分"
		xStr = xStr & "                     , Null 業者相場品区分"
		xStr = xStr & "                     , 0 AS 単価ｱﾝﾏｯﾁ区分"
		xStr = xStr & "                     , M_企業食材.新仕入先開始日"
		xStr = xStr & "                     , Null 登録日付"
		xStr = xStr & "                     , Null 修正日付"
		xStr = xStr & "                     , Null 企業反映日付"
		xStr = xStr & "                     , Null 食材ID"
		xStr = xStr & "                     , M_企業食材.新振替単価開始日"
		xStr = xStr & "                     , M_企業食材.振替単価適用区分"
		xStr = xStr & "                     , M_企業食材.新振替単価"
		xStr = xStr & "                     , M_企業食材.新振替単価適用区分"
		xStr = xStr & "                     , M_企業食材.配送区分"
		'食材特殊フォーマット使用フラグが立っている場合は「自社管理項目・商品区分」出力
		if apintTokusyuFlg = 1 then	
			xStr = xStr & "                 , M_企業食材.商品区分"
			xStr = xStr & "                 , M_企業食材.自社管理項目"
		end if
		
		'2013/05/21 add sato
		if apintTokusyuFlg = 2 then	
			xStr = xStr & "                 , M_企業食材.商品区分"
			xStr = xStr & "                 , M_企業食材.自社管理項目"
			xStr = xStr & "                 , M_企業食材.ロス管理対象区分"
			xStr = xStr & "                 , M_企業食材.新半製品開始日"
			xStr = xStr & "                 , M_企業食材.新半製品原価"
		end if
		
		xStr = xStr & "                     , 1 AS 使用区分"
		xStr = xStr & "                     , 1 AS 現使用区分"
		xStr = xStr & "                     , '9999/99/99' AS 店舗別食材終了日"
		xStr = xStr & "                     , 0 AS 食材設定FLG"
		xStr = xStr & "                     , 99999 AS 仕入先選択FLG"
		xStr = xStr & "                  FROM M_企業食材"
		xStr = xStr & "                 WHERE 企業CD = " & aglngKigyoCd
		If aglngDaibunruiCd <> "NOSELECT" Then
			xStr = xStr & " AND 大分類CD = " & aglngDaibunruiCd
		End If
		If Request("txtFrom") <> "" Then
			xStr = xStr & " AND 企業食材CD >= '" & request("txtFrom") & "'"
		End If
		If Request("txtTo") <> "" Then
			xStr = xStr & " AND 企業食材CD <= '" & request("txtTo") & "'"
		End If
		If Request("txtName") <> "" Then
			xStr = xStr & " AND 企業食材名称 Like '%" & Request("txtName") & "%'"
		End If
	End If
	xStr = xStr & "               ) AS WK_食材"
	'                             △△△△△△△ サブクエリ(WK_食材)終了 △△△△△△△
	xStr = xStr & "          LEFT JOIN M_企業仕入先"
	xStr = xStr & "            ON WK_食材.企業CD = M_企業仕入先.企業CD AND WK_食材.業者CD = M_企業仕入先.仕入先CD"
	xStr = xStr & "          LEFT JOIN M_大分類"
	xStr = xStr & "            ON WK_食材.企業CD = M_大分類.企業CD AND WK_食材.大分類CD = M_大分類.大分類CD"
	xStr = xStr & "          LEFT JOIN M_中分類"
	xStr = xStr & "            ON WK_食材.企業CD = M_中分類.企業CD AND WK_食材.大分類CD = M_中分類.大分類CD AND WK_食材.中分類CD = M_中分類.中分類CD"
	xStr = xStr & "          LEFT JOIN (SELECT 企業CD,店舗CD AS 配送部門CD,店舗名称 AS 配送部門名称 FROM M_店舗 WHERE 店舗区分=2) AS WK_配送部門"
	xStr = xStr & "            ON WK_食材.企業CD = WK_配送部門.企業CD AND WK_食材.配送部門CD = WK_配送部門.配送部門CD"
	xStr = xStr & "          LEFT JOIN M_単位 AS WK_単価単位"
	xStr = xStr & "            ON WK_食材.単価単位 = WK_単価単位.単位CD"
	xStr = xStr & "          LEFT JOIN M_単位 AS WK_発注単位"
	xStr = xStr & "            ON WK_食材.発注単位 = WK_発注単位.単位CD"
	xStr = xStr & "          LEFT JOIN M_単位 AS WK_調理単位"
	xStr = xStr & "	           ON WK_食材.調理単位CD = WK_調理単位.単位CD"
	xStr = xStr & "          LEFT JOIN M_単位 AS WK_本部在庫単位"
	xStr = xStr & "            ON WK_食材.本部在庫単位 = WK_本部在庫単位.単位CD"
	xStr = xStr & "          LEFT JOIN M_単位 AS WK_本部発注単位"
	xStr = xStr & "            ON WK_食材.本部発注単位 = WK_本部発注単位.単位CD"
	xStr = xStr & "          LEFT JOIN M_棚番"
	xStr = xStr & "            ON WK_食材.企業CD = M_棚番.企業CD AND WK_食材.棚番CD = M_棚番.棚番CD"
	xStr = xStr & "         WHERE CASE WHEN M_企業仕入先.企業CD Is Null"
	xStr = xStr & "                    THEN CASE WHEN WK_食材.半製品区分 = 1 THEN 0 ELSE 1 END"
	xStr = xStr & "                    ELSE 0"
	xStr = xStr & "                END = 0"
	If Request("chkUnMatch") ="on" Then
		xStr = xStr & " AND 単価ｱﾝﾏｯﾁ区分 = 1"
	End If
	'*************  下記からOR条件 ▼▼
	If Request("chkUse") = "on" Or Request("chkNoUse") = "on" Or Request("chkUnMisiyou") = "on" Then
		xStr = xStr & "   AND ( (1<>1)"
		If Request("chkUse") = "on" Then
			xStr = xStr & " OR (    使用区分 = 1"
			xStr = xStr & "     AND 取扱終了日 >='" & apstrSysDate & "'"
			xStr = xStr & "     AND 店舗別食材終了日 >='" & apstrSysDate & "'"
			xStr = xStr & "     AND 食材設定FLG = 0"
			xStr = xStr & "     AND 仕入先選択FLG <> 0"
			xStr = xStr & "    )"
		End If
		If Request("chkNoUse") = "on" Then
			xStr = xStr & " OR (    (使用区分 = 0 OR 取扱終了日 <'" & apstrSysDate & "')"
			xStr = xStr & "     AND (食材設定FLG = 0 AND 仕入先選択FLG <> 0 AND 店舗別食材終了日 >='" & apstrSysDate & "')"
			xStr = xStr & "    )"
		End If
		If Request("chkUnMisiyou") = "on" then
			xStr = xStr & " OR (   店舗別食材終了日 <'" & apstrSysDate & "'"
			xStr = xStr & "     OR 食材設定FLG <> 0"
			xStr = xStr & "     OR 仕入先選択FLG = 0"
			xStr = xStr & "    )"
		End If
		xStr = xStr & "       )"
	End If
	'*************  下記からOR条件 ▲
	If Request("chkNowUse") = "on" Then
		xStr = xStr & " AND 現使用区分 = 1 "
	End If
	xStr = xStr & "       ) TBL_食材"
	'                     △△△△△△△ サブクエリ(TBL_食材)終了 △△△△△△△
	xStr = xStr & " ORDER BY"
	xStr = xStr & "       企業食材CD"
	
End Sub
%>

<%
Sub	asSet_DownLoadFile
'************************************************************************
'*	関数名		: asSet_DownLoadFile 
'*	機能概要	: ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙの取得
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: 2001/12/14 Ver 001 版数を001とする  by 宮城
'*				: 2005/02/22 Ver 002 配送区分等の追加　by Motono 
'*				: 2005/07/29 Ver 003 UL/DL改変(配送部門・配送パターン・店舗単価適用区分)対応　by toho大森
'*				: 2013/02/08 Rev 13.2.8  項目『自社管理項目』追加 by 渡邉
'*				: Rev 13.3.21  メモリ不足エラー対応 by吉村
'*　      　　	: Rev 13.5.21  項目『ロス管理対象区分』『新半製品開始日』『新半製品原価』追加 by 佐藤
'************************************************************************
Dim xHed
Dim xColCount
Dim xFirst
Dim xIsTokuteiKigyo
Dim xIdx


'UL/DLフォーマット改変
'    xHed="企業CD,企業食材CD,企業食材名称,企業食材ｶﾅ名称,半製品区分,大分類CD,"
'    xHed=xHed & "大分類名称,中分類CD,中分類名称,業者CD,業者名称,業者食材CD,"
'    xHed=xHed & "業者食材名称,業者食材ｶﾅ名称,規格,規格ｶﾅ名称,取扱開始日,取扱終了日,"
'    xHed=xHed & "本部旧売価,店舗旧売価,新単価開始日,本部新売価,店舗新売価,単価単位,"
'    xHed=xHed & "単価単位名称,発注入数,発注単位,発注単位名称,消費税区分,発注区分,"
'    xHed=xHed & "物流区分,諸口区分,相場品区分,配送部門CD,配送部門名称,調理単位CD,"
'    xHed=xHed & "調理単位名称,調理倍率,廃棄率,仕入区分,経費区分,棚番CD,棚番名称,"
'    xHed=xHed & "本部在庫単位,本部在庫単位名称,本部発注単位,本部発注単位名称,本部入数,"
'    xHed=xHed & "振替単価,半製品原価,業者本部旧売価,業者店舗旧売価,業者新単価開始日,"
'    xHed=xHed & "業者本部新売価,業者店舗新売価,業者単価単位,業者発注入数,業者発注単位,"
'    xHed=xHed & "業者消費税区分,業者発注区分,業者物流区分,業者相場品区分,"
''∞∞∞ 項目追加 05/02/22 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
'    xHed=xHed & "新振替単価開始日,振替単価適用区分,新振替単価,新振替単価適用区分,配送区分,最終行ﾌﾗｸﾞ,"
''∞∞∞ 項目追加 05/02/22 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞
	
	'発注基本データ取得
	If Not afGetHKihonDate() Then
		apintTokusyuFlg = 0
	End If
	
	xHed="企業CD,企業食材CD,企業食材名称,企業食材ｶﾅ名称,半製品区分,大分類CD,"
	xHed=xHed & "大分類名称,中分類CD,中分類名称,業者CD,業者名称,業者食材CD,"
	xHed=xHed & "業者食材名称,業者食材ｶﾅ名称,規格,規格ｶﾅ名称,取扱開始日,取扱終了日,"
	xHed=xHed & "本部旧売価,店舗旧売価,店舗旧単価適用区分,新単価開始日,本部新売価,"
	xHed=xHed & "店舗新売価,店舗新単価適用区分,単価単位,単価単位名称,発注入数,"
	xHed=xHed & "発注単位,発注単位名称,消費税区分,発注区分,物流区分,諸口区分,"
	xHed=xHed & "相場品区分,配送ﾊﾟﾀｰﾝCD,配送区分,配送部門CD,配送部門名称,調理単位CD,"
	xHed=xHed & "調理単位名称,調理倍率,廃棄率,仕入区分,経費区分,棚番CD,棚番名称,"
	xHed=xHed & "本部在庫単位,本部在庫単位名称,本部発注単位,本部発注単位名称,本部入数,"
	xHed=xHed & "新振替単価開始日,振替単価適用区分,振替単価,新振替単価適用区分,"
	xHed=xHed & "新振替単価,半製品原価,本部配送ﾊﾟﾀｰﾝCD,業者本部旧売価,業者店舗旧売価,"
	xHed=xHed & "業者店舗旧単価適用区分,業者新単価開始日,業者本部新売価,業者店舗新売価,"
	xHed=xHed & "業者店舗新単価適用区分,業者単価単位,業者発注入数,業者発注単位,"
	xHed=xHed & "業者消費税区分,業者発注区分,業者物流区分,業者相場品区分,"	
	
	'M_発注基本.食材特殊フォーマット使用フラグ確認
	select case apintTokusyuFlg
	case 0
        xHed = xHed & "最終行ﾌﾗｸﾞ"
        xColCount = 74
	
	case 1
        xHed = xHed & "商品区分,自社管理項目,"
        xHed = xHed & "最終行ﾌﾗｸﾞ"
        xColCount = 76
	case 2
        xHed = xHed & "商品区分,自社管理項目,"
        xHed = xHed & "ロス管理対象区分,新半製品開始日,新半製品原価," '2013/05/21 add sato
        xHed = xHed & "最終行ﾌﾗｸﾞ"
        xColCount = 79	
	end select
	

	call asMakeSql
	
	'Rev 13.3.21にてメモリ不足エラー対応実施。共通関数cfMkArraySearchDataを使用せず直接出力
	
	If Not(cfConnectDatabase) Then
		'DB接続エラー
		Call asErrorHTML(SQL_NG)
		Exit sub
	End If
	
	'エラー時も次のステップへ進む
	On Error Resume Next
	
	'SQL発行
	objConn.CommandTimeout = SQL_TIMEOUT
	objRS.Open xStr,objConn,3
	
	If err<>0 Then
		'SQLエラー
		Call cfCloseDatabase
		Call asErrorHTML(SQL_NG)
		Exit sub
	End If
	
	If objRS.EOF = True Then
		'検索データ無し
		Call cfCloseDatabase
		Call asErrorHTML(SQL_DATA_NONE)
		Exit sub
	End If
	
	xFirst = True
	
	'ﾀﾞｳﾝﾛｰﾄﾞ
	Response.Expires = 0
	Response.Buffer = true
	Response.Clear
	'HTTPヘッダ
	Response.AddHeader "Content-Disposition","filename=M_Ksyokuzai.csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	
	Do Until objRS.eof
		xIsTokuteiKigyo = (CStr(objRS(0)) = P_CON_TOKUTEI_KIGYOCD)
		If xFirst Then
			'先頭行にて、企業CD（6342502:亀の井）以外は、csvヘッダ出力
			If Not(xIsTokuteiKigyo) Then
			    Response.Write xHed
			    Response.Write VbNewLine
			    Response.flush
		    End If
		    xFirst = False
		End If
		
		For xIdx = 0 To xColCount - 1
			Select Case xIdx
			Case 2,3,6,8,10,12,13,14,15,16,17,21,26,29,38,40,46,48,50,52,62,74
				'文字列項目は「"値"」
				Response.Write """" & objRS(xIdx) &  ""","
			Case 1,11
				'食材CD項目は「"[値]"」(特定企業（6342502:亀の井）は[]無し)
				If xIsTokuteiKigyo Then
					Response.Write """" & objRS(xIdx) & ""","
				Else
					Response.Write """[" & objRS(xIdx) & "]"","
				End If
			Case Else
				'その他数値項目
				Response.Write objRS(xIdx) & ","
			End Select
		Next
		'最終項目の後に「"e",」を付加
		Response.Write """e"","
		Response.Write VbNewLine
		Response.flush
		
		'次の行へ
		objRS.MoveNext
	Loop
	
	Call cfCloseDatabase
	
	Response.end
	
end sub
%>

<!-- add-sta 2005/08/17 by H.Abe Rev5.8.17 -->
<%
Function afCalcTanka_HTML(apHTanka,apTTanka,apKbn)
'************************************************************************
'*  関数名　　: Function afCalcTanka_HTML() 
'*  版数　　　: 001
'*  機能概要　: 単価HTMLを作成
'*  引数　　　: apHTanka:	本部単価
'*            : apTTanka:	店舗単価
'*            : apKbn   :	単価適用区分
'*  戻り値　　: 計算された単価
'*  備考　　　:
'*  更新履歴　: 2005/08/17 Rev5.8.17 版数を001とする by 安倍
'************************************************************************
	afCalcTanka_HTML = 0

	' 単価適用区分が"UP率"であるならば
	If apKbn = "0" Then
		' "UP率"に0が設定されているならば
		If apTTanka = 0 Then
			' 店舗単価に本部単価の値をそのまま設定
			afCalcTanka_HTML = apHTanka
		Else
			afCalcTanka_HTML = apHTanka + (apHTanka * (apTTanka / 100))
		End If
	' 単価適用区分が"UP金額"であるならば
	ElseIf apKbn = "1" Then
		afCalcTanka_HTML = apHTanka + apTTanka
	' 単価適用区分が"固定金額"であるならば
	Else
		afCalcTanka_HTML = apTTanka
	End If
End Function
%>

<%
Sub asCreateTekiyouKbn_HTML(apTanka,apKbn)
'************************************************************************
'*  関数名　　: Sun asCreateTekiyouKbn_HTML() 
'*  機能概要　: 単価適用区分HTMLを作成
'*  引数　　　: apTanka:	単価
'*            : apKbn  :	単価適用区分
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/17 Rev5.8.17 版数を001とする by 安倍
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<%	If IsNull(apTanka) Or IsNull(apKbn) Then %>
		&nbsp;
<%	Else %>
		<%=Formatnumber(apTanka,2)%>
<%		' 単価適用区分が"UP率"ならば
		If apKbn = "0" Then %>
			(UP率(%))
<%		' 単価適用区分が"UP金額"ならば
		ElseIf apKbn = "1" Then %>
			(UP金額)
<%		' 単価適用区分が"固定金額"ならば
		Else %>
			(固定金額)
<%		End If
	End If
End Sub
%>
<!-- add-end 2005/08/17 by H.Abe Rev5.8.17 -->

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp";
}
function MovePage(xNum)
{
	ajDisable();
	frmChgPage.hidKensakuHoukou.value=1
	frmChgPage.hidRcdNumber.value=<% = HYOUJI_KENSU%> * (xNum - 2);
	frmChgPage.submit();
}

function ajPrevOK(){
    parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
}

function ajDisable(){
<%
	select case agblnResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
%>
	frmChgPage.btnBack.setAttribute("disabled", true);
<%
	case BUTTON_BOTH
	'途中のページのときの処理
%>
	frmChgPage.btnBack.setAttribute("disabled", true);
	frmChgPage.btnNext.setAttribute("disabled", true);
<%
	case BUTTON_NEXT
	'最初のページのときの処理
%>
	frmChgPage.btnNext.setAttribute("disabled", true);
<%
	end select
%>
	frmChgPage.selPage.setAttribute("disabled", true);
}
//-->
</script>



<%
Function afGetHKihonDate()
'************************************************************************
'*  関数名		: Function afGetHKihonDate()
'*  機能概要	: 発注基本データ取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*　更新履歴　　: 2013/02/08 Rev 13.2.8  項目『自社管理項目』追加 by 渡邉
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
	
	afGetHKihonDate = False
	
	'M_発注基本
	xSql = ""
	xSql = xSql & "SELECT ISNULL(食材特殊フォーマット使用フラグ,0)"
	xSql = xSql & "  FROM M_発注基本"
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
	
	'SQL実行
	Select Case cfMkArraySearchData(xSql,xCnt,xData,true)
		case SQL_DATA_NONE
			apintTokusyuFlg = 0
		case SQL_NG
			call asErrorHTML(SQL_NG)
			exit Function
		Case SQL_SUCCESS
			apintTokusyuFlg = Cint(xData(0,0))
	end select
		
	'正常終了
	afGetHKihonDate = True
	
End Function
%>