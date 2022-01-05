<%@ Language=VBScript %>
<% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : body.asp
'*  機能概要    : 検索結果を表示
'*  備考        :
'*  更新履歴    : 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">
</HEAD>

<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ
	Dim agintHyoujiKensu	'表示件数
	Dim agstrSQL			'SELECT句
	
	If Request("hidKensakuHoukou") = "" Then
		Call asEditTable(false)
		Call asEditDefault()
	Else
		Call asEditTable(true)
	End If
%>


<%
Sub asEditDefault()
%>
	<BODY onload="frmInit.submit();" >
	<FORM action="bottom.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrTenpoFlg=<%=Request.QueryString("apstrTenpoFlg")%>&apstrFcKbn=<%=Request.QueryString("apstrFcKbn")%>&apstrFcKigyo=<%=Request.QueryString("apstrFcKigyo")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrDataFmt=<%=Request.QueryString("apstrDataFmt")%>&hidSQL=<%=replace(agstrSQL,"+","dum_plus")%>" method="post" name="frmInit" target="fraBottom">
	</FORM>
	</BODY>
	</HTML>
<%
End Sub
%>
<%
Sub asEditTable(HyojiFlg)
	agintHyoujiKensu = Request("selHyoujiKensuList")

	dim apintTenpo_From		'検索条件(店舗FROM)
	dim apintTenpo_To		'検索条件(店舗TO)
	dim apstrTenpo_Nm		'検索条件(店舗名称)
	dim apstrSQL			'SQL文格納変数

	if Request("txtFrom")="" then
		apintTenpo_From = 0
	else
		apintTenpo_From = cint(Request("txtFrom"))
	end if

	if Request("txtTo")="" then
		apintTenpo_To = 9999
	else
		apintTenpo_To = cint(Request("txtTo"))
	end if
	
	if Request("txtKana")="" then
		apstrTenpo_Nm = ""
	else
		apstrTenpo_Nm = Request("txtKana")
	end if
	
	if not Request.QueryString("apstrKigyo") = "NOSELECT" then
		apstrSQL = ""
		if Request.QueryString("apstrDataFmt") = "12" then	'企業CD＆店舗CD
			apstrSQL = apstrSQL & "SELECT RIGHT('0000000' + CONVERT(VARCHAR,M店舗.企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,M店舗.店舗CD),4) as 店舗CD, "
		else
			apstrSQL = apstrSQL & "SELECT M店舗.店舗CD, "
		end if
		if Request.QueryString("apstrFcKbn") <> "3" then	'ｽｰﾊﾟｰﾊﾞｲｻﾞｰ以外
			apstrSQL = apstrSQL & "       店舗名称 "
		else                                                'ｽｰﾊﾟｰﾊﾞｲｻﾞｰ ﾛｸﾞｲﾝﾕｰｻﾞの企業以外は企業名も表示
			apstrSQL = apstrSQL & "       店舗名称 + CASE WHEN M店舗.企業CD = " & Request.QueryString("apstrKigyo") & " THEN '' ELSE '(' + 企業略称 + ')' END "
		end if
		if Request.QueryString("apstrDataFmt") = "12" then	'企業CD＆店舗CD
			apstrSQL = apstrSQL & " ,CASE WHEN M店舗.企業CD = " & Request.QueryString("apstrKigyo") & " THEN 0 ELSE 1 END AS ソート順 "
		end if
		apstrSQL = apstrSQL & "FROM M_店舗 M店舗 "
		'M_宅配ｼｽﾃﾑ管理に登録があるもののみ対象 
		apstrSQL = apstrSQL & "INNER JOIN M_宅配ｼｽﾃﾑ管理 "
		apstrSQL = apstrSQL & "ON M店舗.企業CD = M_宅配ｼｽﾃﾑ管理.企業CD "
		apstrSQL = apstrSQL & "AND M店舗.店舗CD = M_宅配ｼｽﾃﾑ管理.店舗CD "
		if Request.QueryString("apstrFcKbn") = "3" then	'ｽｰﾊﾟｰﾊﾞｲｻﾞｰ
			apstrSQL = apstrSQL & "INNER JOIN M_SVR担当店舗 MSVR担当店舗 "
			apstrSQL = apstrSQL & "ON M店舗.企業CD = MSVR担当店舗.企業CD "
			apstrSQL = apstrSQL & "AND M店舗.店舗CD = MSVR担当店舗.店舗CD "
			apstrSQL = apstrSQL & "INNER JOIN M_企業 M企業 "
			apstrSQL = apstrSQL & "ON M企業.企業CD = MSVR担当店舗.企業CD "
		end if
		apstrSQL = apstrSQL & "LEFT JOIN M_店舗詳細 M店舗詳細 "
		apstrSQL = apstrSQL & "ON M店舗.企業CD = M店舗詳細.企業CD "
		apstrSQL = apstrSQL & "AND M店舗.店舗CD = M店舗詳細.店舗CD "
		apstrSQL = apstrSQL & "LEFT JOIN M_企業修正 M企業修正 "
		apstrSQL = apstrSQL & "ON M店舗.企業CD = M企業修正.企業CD "
		if Request.QueryString("apstrFcKbn") = "1" then	'FCｼﾞｰ
			apstrSQL = apstrSQL & "WHERE M店舗.FCｵｰﾅｰ企業CD = " & Request.QueryString("apstrKigyo") & " "
			if Request.QueryString("apstrFcKigyo") <> "" then
				apstrSQL = apstrSQL & "AND M店舗.企業CD = " & Request.QueryString("apstrFcKigyo") & " "
			end if
		elseif Request.QueryString("apstrFcKbn") = "2" then	'FCｻﾞｰ
			if cstr(Request("apstrFcKigyo")) =  Request.QueryString("apstrKigyo") then
				apstrSQL = apstrSQL & "WHERE M店舗.企業CD = " & Request.QueryString("apstrKigyo") & " "
			else
				apstrSQL = apstrSQL & "WHERE (M店舗.FCｻﾞｰ企業CD = " & Request.QueryString("apstrKigyo") & " "
				if Request.QueryString("apstrFcKigyo") = "" then
					apstrSQL = apstrSQL & "OR M店舗.企業CD = " & Request.QueryString("apstrKigyo") & " "
				else
					apstrSQL = apstrSQL & "AND M店舗.企業CD = " & Request.QueryString("apstrFcKigyo") & " "
				end if
				apstrSQL = apstrSQL & ") "
			end if
		elseif Request.QueryString("apstrFcKbn") = "3" then	'ｽｰﾊﾟｰﾊﾞｲｻﾞｰ
			apstrSQL = apstrSQL & "WHERE MSVR担当店舗.ﾛｸﾞｲﾝ企業CD = " & Request.QueryString("apstrKigyo") & " "
			apstrSQL = apstrSQL & "AND MSVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID = '" & SESSION("LogonID") & "' "
			'↓add-sta↓ 2010/02/02 By 鈴木
			If Request.QueryString("apstrFcKigyo") <> "" Then
				apstrSQL = apstrSQL & "AND M店舗.企業CD = " & Request.QueryString("apstrFcKigyo") & " "
			End If
			'↑add-end↑ 2010/02/02 By 鈴木
		else	'通常企業
			apstrSQL = apstrSQL & "WHERE M店舗.企業CD = " & Request.QueryString("apstrKigyo") & " "
		end if
		'店舗CDFrom
		if apintTenpo_From <> "" then
			apstrSQL = apstrSQL & "AND M店舗.店舗CD   >= " & apintTenpo_From & " "
		end if

		'店舗CDTo
		if apintTenpo_To <> "" then
			apstrSQL = apstrSQL & "AND M店舗.店舗CD   <= " & apintTenpo_To & " "
		end if
			
		'店舗名
		if apstrTenpo_Nm <> "" then
			apstrSQL = apstrSQL & "AND M店舗.店舗名称 LIKE '%" & apstrTenpo_Nm & "%' "
		end if
	
		if Request.QueryString("apstrTenpoFlg") = "0" then	'店舗
			apstrSQL = apstrSQL & "AND M店舗.店舗区分 = 0 "
		elseif Request.QueryString("apstrTenpoFlg") = "1" then	'店舗・本部
			apstrSQL = apstrSQL & "AND (M店舗.店舗区分 = 0 OR M店舗.店舗区分 = 1) "
		elseif Request.QueryString("apstrTenpoFlg") = "2" then	'店舗・配送
			apstrSQL = apstrSQL & "AND (M店舗.店舗区分 = 0 OR M店舗.店舗区分 = 2) "
		elseif Request.QueryString("apstrTenpoFlg") = "3" then	'本部・配送
			apstrSQL = apstrSQL & "AND (M店舗.店舗区分 = 1 OR M店舗.店舗区分 = 2) "
		end if
		apstrSQL = apstrSQL & "AND (CASE WHEN M店舗詳細.ASPITﾃﾞｰﾀ終了日付 <> '9999/99/99' "
		apstrSQL = apstrSQL & "THEN CONVERT(VARCHAR,DATEADD(MONTH,M企業修正.終了店舗表示期間,M店舗詳細.ASPITﾃﾞｰﾀ終了日付),111) "
		apstrSQL = apstrSQL & "ELSE '9999/99/99' END) >= '" & cstr(Request("apstrBaseDate")) & "' "
		if Request.QueryString("apstrDataFmt") = "12" then	'企業CD＆店舗CD
			apstrSQL = apstrSQL & " ORDER BY ソート順, M店舗.企業CD,M店舗.店舗CD"
		else
			apstrSQL = apstrSQL & " ORDER BY M店舗.店舗CD"
		end if

		'検索開始レコード位置設定
		agintRcdNum = Request("hidRcdNumber")
		'検索データの取得
		if HyojiFlg = true then
			agintResultFlg = cfMkSearchTbl(apstrSQL,Request("hidKensakuHoukou"),agintHyoujiKensu,agintRcdNum,agintTotalData,agvalTblData,true)
		else
			agstrSQL=apstrSQL
		end if
	else
		agintResultFlg=SQL_DATA_NONE
	end if	

	if HyojiFlg = true then
		select case agintResultFlg
		case SQL_DATA_NONE
		'データ無し処理
			call asNullHTML
		case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			call asDelHTML
		case SQL_NG
		'DBエラー時の処理
			call asErrorHTML		
		case else
		'HTML文作成
			call asEditHTML
		end select
	end if	
End Sub
%>
<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML() 
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2009/06/04 Ver 001 版数を001とする  by 田中
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
	'HTML作成
	%>
<script Language="JavaScript">
<!--
//前のデータ
function movePrev() {
	frmPageMove.hidKensakuHoukou.value=2;
	frmPageMove.submit();
}
//次のデータ
function moveNext() {
	frmPageMove.hidKensakuHoukou.value=1;
	frmPageMove.submit();
}
//指定ページへ
function movePage(targetPage) {
	frmPageMove.hidKensakuHoukou.value=1;
	frmPageMove.hidRcdNumber.value=<% =agintHyoujiKensu %> * (targetPage - 2);
	frmPageMove.submit();
}
//チェックフラグ更新
function fncUpdateHidChkFlg(apintTenpoCd,apintFlg)
{
	if (apintFlg==true){
		apintFlg=1;
	}else if (apintFlg==false){
		apintFlg=0;
	}
	if (parent.fraBottom.document.frmClear.hidKensu.value == 1){
		if (parent.fraBottom.document.frmClear.hidTenpoCd.value == apintTenpoCd){
			parent.fraBottom.document.frmClear.hidChkFlg.value=apintFlg;
		}
	}else{
		for (i3=0;i3<parent.fraBottom.document.frmClear.hidTenpoCd.length;i3++){
			if (parent.fraBottom.document.frmClear.hidTenpoCd[i3].value ==apintTenpoCd){
				parent.fraBottom.document.frmClear.hidChkFlg[i3].value=apintFlg;
				break
			}
		}
	}
}
//全選択解除
function Sentakukaisyo()
{
	if (<% = ubound(agvalTblData,2) + 1%>==1){
		document.frmBody.elements["chkSentaku"].checked = false;
		fncUpdateHidChkFlg(document.frmBody.elements["chkSentaku"].value,0);
		fncSetValue(document.frmBody.elements["chkSentaku"].value,lblTenpoNm.innerHTML,0)
	}else{
		for (i=0; i<<% = ubound(agvalTblData,2) + 1%>; i++){
			document.frmBody.elements["chkSentaku"][i].checked = false;
			fncUpdateHidChkFlg(document.frmBody.elements["chkSentaku"][i].value,0);
			fncSetValue(document.frmBody.elements["chkSentaku"][i].value,lblTenpoNm[i].innerHTML,0)
		}
	}
}
//全選択
function Sentaku()
{
	if (<% = ubound(agvalTblData,2) + 1%>==1){
		document.frmBody.elements["chkSentaku"].checked = true;
		fncUpdateHidChkFlg(document.frmBody.elements["chkSentaku"].value,1);
		fncSetValue(document.frmBody.elements["chkSentaku"].value,lblTenpoNm.innerHTML,1)
}else{
		for (i=0; i<<% = ubound(agvalTblData,2) + 1%>; i++){
			document.frmBody.elements["chkSentaku"][i].checked = true;
			fncUpdateHidChkFlg(document.frmBody.elements["chkSentaku"][i].value,1);
			fncSetValue(document.frmBody.elements["chkSentaku"][i].value,lblTenpoNm[i].innerHTML,1)
		}
	}
}
//チェックボックス設定
function fncSetChk()
{
	if (<% = ubound(agvalTblData,2) + 1%>==1){
		if (parent.fraBottom.document.frmClear.hidKensu.value == 1){
			if (parent.fraBottom.document.frmClear.hidChkFlg.value==1){
				document.frmBody.elements["chkSentaku"].checked = true;
			}else{
				document.frmBody.elements["chkSentaku"].checked = false;
			}
		}else{
			for (i2=0;i2<parent.fraBottom.document.frmClear.hidTenpoCd.length;i2++){
				if (document.frmBody.elements["chkSentaku"].value == parent.fraBottom.document.frmClear.hidTenpoCd[i2].value){
					if (parent.fraBottom.document.frmClear.hidChkFlg[i2].value==1){
						document.frmBody.elements["chkSentaku"].checked = true;
					}else{
						document.frmBody.elements["chkSentaku"].checked = false;
					}
					break
				}
					
			}
		}
	}else{
		for (i=0; i<<% = ubound(agvalTblData,2) + 1%>; i++){
			if (parent.fraBottom.document.frmClear.hidKensu.value == 1){
				if (parent.fraBottom.document.frmClear.hidChkFlg.value==1){
					document.frmBody.elements["chkSentaku"].checked = true;
				}else{
					document.frmBody.elements["chkSentaku"].checked = false;
				}
			}else{
				for (i2=0;i2<parent.fraBottom.document.frmClear.hidTenpoCd.length;i2++){
					if (document.frmBody.elements["chkSentaku"][i].value == parent.fraBottom.document.frmClear.hidTenpoCd[i2].value){
						if (parent.fraBottom.document.frmClear.hidChkFlg[i2].value==1){
							document.frmBody.elements["chkSentaku"][i].checked = true;
						}else{
							document.frmBody.elements["chkSentaku"][i].checked = false;
						}
						break
					}
					
				}
			}
		}
	}
	
}
//呼び出し元設定
function fncSetValue(iTenpoCd,iTenpoNm,apintFlg2){
	var strTenpoCd		//店舗コード
	var strTenpoCd2
	var strTenpoNm		//店舗名称
	var blnMutchFlg		//マッチフラグ
	var intIdx			//繰り返し処理用添え字
	var blnSelFlg		//選択フラグ	
	blnMutchFlg = false;
	strTenpoCd = iTenpoCd + ' ';
	strTenpoNm = iTenpoNm;
	
	if (<%= Request.QueryString("apstrDataFmt")%>==12){
		strTenpoCd=strTenpoCd.substring(0,12);
		if (strTenpoCd.substring(0,8)==<%=Request.QueryString("apstrKigyo")%>){
			strTenpoCd2='00000000' + strTenpoCd.substring(8,12);
		}else{
			strTenpoCd2=strTenpoCd.substring(0,12);
		}
	}else{
		strTenpoCd2=strTenpoCd.substring(0,strTenpoCd.length -1);	
		strTenpoCd=strTenpoCd.substring(0,strTenpoCd.length -1);
	}
	
	if (apintFlg2==true && (parent.opener.document.<%= Request.QueryString("selTenpo") %>[0].value=='NOSELECT' || parent.opener.document.<%= Request.QueryString("selTenpo") %>[0].value=='0')) {	//add by doi
		parent.opener.document.<%= Request.QueryString("selTenpo") %>[0].selected = false;
	}
<%
	'選択店舗コードと等しい店舗コードをリストボックスの範囲より検索し
	'一致した行を選択行とする
%>	
	for (intIdx=0; intIdx<parent.opener.document.<%= Request.QueryString("selTenpo") %>.length ;intIdx++){
		//選択CDが引数である場合その行を選択状態とする。
		if ((strTenpoCd == parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].value) || (strTenpoCd2 == parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].value))  {
			parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].selected = apintFlg2;
			blnMutchFlg = true;
			break;
		}
	}

<%
	'もしリストボックスに無いときは最終行に追加し、
	'一致した行を選択行とする
%>				
	if (blnMutchFlg == false){
		parent.opener.document.<%= Request.QueryString("selTenpo") %>.length = intIdx + 1;
	    parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].value = strTenpoCd;
	    parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].text = strTenpoNm;
		parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].selected = true;
	}
	//チェック済がない場合、「選択なし」を選択
	blnSelFlg=false;
	if (parent.fraBottom.document.frmClear.hidKensu.value == 1){
		if (parent.fraBottom.document.frmClear.hidChkFlg.value==1){
			blnSelFlg=true;
		}
	}else{
		for (i4=0;i4<parent.fraBottom.document.frmClear.hidTenpoCd.length;i4++){
			if (parent.fraBottom.document.frmClear.hidChkFlg[i4].value ==1){
				blnSelFlg=true;
				break
			}
		}
	}
	if (blnSelFlg==false){
		if (parent.opener.document.<%= Request.QueryString("selTenpo") %>[0].value=='NOSELECT' || parent.opener.document.<%= Request.QueryString("selTenpo") %>[0].value=='0') { //add by doi
			if (parent.opener.document.<%= Request.QueryString("selTenpo") %>[0].selected==false) {
				parent.opener.document.<%= Request.QueryString("selTenpo") %>[0].selected = true;
			}
		}
	}
}

-->
</script>
	<BODY onload="fncSetChk();">
	
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		'検索結果データ表示
		call asKekkaTbl
		%>
		</BODY>
		</HTML>
		<%
	case BUTTON_BACK
	'最後のページのときの処理
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 
				onclick=movePrev();></TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 disabled>
				</TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		Call asKekkaTbl
		Call asMovePage
		%>
		</BODY>
		</HTML>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1
				onclick=movePrev();></TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1
				onclick=moveNext();></TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		Call asKekkaTbl
		Call asMovePage
		%>
		</FORM>
		</BODY>
		</HTML>
		<%
	case BUTTON_NEXT
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 disabled>
				</TD>
				<TD NOWRAP align=center height=27px valign=top>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 
				onclick=moveNext();></TD>
			</TR>
		</TABLE>
		<%
		'検索結果データ表示
		Call asKekkaTbl
		Call asMovePage
		%>
		</BODY>
		</HTML>
		<%
	end select %>

<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/06/04 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim apintIndex
Dim xIdx			'一時INDEX
Dim xPage			'現在ページ
Dim xPageMax		'総ページ数
	
	' 現在ページ
	xPage = agintRcdNum/CInt(agintHyoujiKensu)+1
	' 総ページ数
	xPageMax = (agintTotalData + agintHyoujiKensu - 1) \ agintHyoujiKensu

	%>
	<form action="body.asp" method="post" name="frmBody" target="fraBody" onsubmit="return false">
<!--	<table width="280px">
	<tr>
	
	<td>-->
	<table width="280px">
	<tr>
		<td align="left">&nbsp;&nbsp;&nbsp;
			<input type="button" value="全選択" style="WIDTH: 70px" id="button1" name="btnChkAll"
			 onclick="Sentaku();">
			<input type="button" value="選択解除" style="WIDTH: 70px" id="button1" name="btnChkNone"
			 onclick="Sentakukaisyo();"></td>
	</tr>
	</TABLE>
	<table WIDTH="280px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center">
		<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_TITLE %> height=15px>
		<FONT color=white>
				件数：<strong><% = agintTotalData %></strong>件（
				<select size="1" name="selPage" onchange="movePage(this.value);">
<%
	For xIdx = 1 To xPageMax
		Response.Write vbTab & vbTab & vbTab & vbTab & vbTab
		If xIdx = xPage Then
			Response.Write "<option value=""" & xIdx & """ selected>" & xIdx & "</option>" & vbCRLF
		Else
			Response.Write "<option value=""" & xIdx & """>" & xIdx & "</option>" & vbCRLF
		End If
	Next
%>				</select> / <% = xPageMax %>ページ）
		</FONT>
		</TD>
	</TR>
	</TABLE>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="280px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<TR>
	<TD width=30px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>&nbsp;</FONT></TD>
	<TD width=55px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>コード</FONT></TD>
	<TD width=200px height=15px align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>店舗名称</FONT></TD>
	</TR>
	<input type="hidden" name="hidFunc" value="<%= Request.QueryString("apstrFunc") %>">
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<TR bgcolor=<% = SUBWIN_TABLE_FIELD %>>
			<!--出力-->
			<TD width="5%" align="center">
				<input name="chkSentaku" type="checkbox" value="<%= agvalTblData(0,apintIndex) %>" onclick="fncUpdateHidChkFlg(this.value,this.checked);fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>',this.checked)">
			</TD>
			<!--店舗CD-->
			<TD width=55px align=right><%= cint(right(agvalTblData(0,apintIndex),4)) %></TD>
			<!--店舗名称-->
			<TD width=200px><label id="lblTenpoNm"><%= agvalTblData(1,apintIndex) %></label></TD>
		</TR>
		<%
		apintIndex = apintIndex + 1
	Loop
	%>
	</TABLE>
<!--	</tr>
	</td>
	</TABLE> -->
	</form>
	<%
end sub
%>


<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/06/04 Ver 001 版数を001とする  by 田中
'************************************************************************

	'HTML作成
	%>
	<BODY>
	<CENTER>
	<STRONG><FONT color=red>検索データはありませんでした</FONT></STRONG>
	<P>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/06/04 Ver 001 版数を001とする  by 田中
'************************************************************************

	'HTML作成
	%>
	<BODY>
	<CENTER>
	<STRONG><FONT color=red>ユーザによりデータが削除されています。<BR>
	検索をやり直してください。</FONT></STRONG>
	<P>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/06/04 Ver 001 版数を001とする  by 田中
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asMovePage()
%>
		<FORM action="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>&apstrTenpoFlg=<%=Request.QueryString("apstrTenpoFlg")%>&apstrFcKbn=<%=Request.QueryString("apstrFcKbn")%>&apstrFcKigyo=<%=Request.QueryString("apstrFcKigyo")%>&apstrFunc=<%=Request.QueryString("apstrFunc")%>&apstrDataFmt=<%=Request.QueryString("apstrDataFmt")%>" method="post" name="frmPageMove" target="fraBody">
		<INPUT type="hidden" name="hidKensakuHoukou" value=1>
		<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
		<INPUT type="hidden" name="selHyoujiKensuList" value=<% = Request("selHyoujiKensuList") %>>
		<INPUT type="hidden" name="txtFrom" value=<% = Request("txtFrom") %>>
		<INPUT type="hidden" name="txtTo" value=<% = Request("txtTo") %>>
		<INPUT type="hidden" name="txtKana" value=<% = Request("txtKana") %>>
		</FORM>
<%
End Sub
%>
