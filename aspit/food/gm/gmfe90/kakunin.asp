<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 販促チラシの確認画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2007/10/18 Rev 001 新規作成  by 田村
'*  更新履歴　　　: 2008/06/16 Rev 8.6.16 識別番号を自動採番から入力に変更 by 大庭
'*  更新履歴　　　: 2009/06/25 Rev 9.6.25 PF2次フェーズ対応 by 土井
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//更新データチェック
function afChkKakunin(xBtnPhase)
{
	//ブランクチェック
	<%'xBtnPhase : 0:登録　1:更新 %>

	//ブランクチェック
	if (xBtnPhase==0){	
		if (csFuncIsBlank(frmKyanpen.hidSikibetuCd,'識別番号')==false){return false;}
		if (csFuncToHankaku(frmKyanpen.hidSikibetuCd)==false){return false;}
		<% csIsNumeric "document.frmKyanpen.hidSikibetuCd" %>
		if (ChkMinus(frmKyanpen.hidSikibetuCd)==false){return false;}
		if (eval(frmKyanpen.hidSikibetuCd.value)==0){
			alert("チラシ識別番号=0は設定できません");
			frmKyanpen.hidSikibetuCd.focus();
			return false;
		}
		if (csFuncChkLength(frmKyanpen.hidSikibetuCd,8)==false){return false;}
	}

	if (csFuncIsBlank(frmKyanpen.hidTirasiNm,'ﾁﾗｼ名称')==false){return false;}

	//全角→半角
	if (csFuncToHankaku(frmKyanpen.txtYear_S)==false){return false;}
	if (csFuncToHankaku(frmKyanpen.txtYear_E)==false){return false;}
	
	//数値チェック
	<% csIsNumeric "document.frmKyanpen.txtYear_S" %>
	<% csIsNumeric "document.frmKyanpen.txtYear_E" %>
	<% csIsNumeric "document.frmKyanpen.txtOrderby" %>	//Rev 9.6.25 表示優先順位
	//マイナス値チェック
	if (ChkMinus(frmKyanpen.txtYear_S)==false){return false;}
	if (ChkMinus(frmKyanpen.txtYear_E)==false){return false;}
	if (ChkMinus(frmKyanpen.txtOrderby)==false){return false;}
	if (eval(frmKyanpen.txtOrderby.value)<1){
		alert("表示優先順位は小数点設定できません");
		frmKyanpen.txtOrderby.focus();
		return false;
	}
	//文字数制限
	if (csFuncChkLength(frmKyanpen.hidTirasiNm,50)==false){return false;}	
	//日付入力有無チェック
	if (frmKyanpen.txtYear_S.value=="" || frmKyanpen.selMonth_S.value=="" || frmKyanpen.selDate_S.value==""){
		if (frmKyanpen.txtYear_S.value==""){
			alert("開始日付を入力して下さい");
			frmKyanpen.txtYear_S.focus();
			return false;
		}
		if (frmKyanpen.selMonth_S.value==""){
			alert("開始日付を選択して下さい");
			frmKyanpen.selMonth_S.focus();
			return false;
		}
		if (frmKyanpen.selDate_S.value==""){
			alert("開始日付を選択して下さい");
			frmKyanpen.selDate_S.focus();
			return false;
		}
	}
	//文字数チェック
	if (frmKyanpen.txtYear_S.value.length!=4){
		alert("開始年数が適切ではありません");
		frmKyanpen.txtYear_S.focus();	
		return false;
	}
	if (frmKyanpen.txtYear_E.value!="" || frmKyanpen.selMonth_E.value!="" || frmKyanpen.selDate_E.value!=""){
		if (frmKyanpen.txtYear_E.value==""){
			alert("終了日付を入力して下さい");
			frmKyanpen.txtYear_E.focus();
			return false;
		}
		if (frmKyanpen.selMonth_E.value==""){
			alert("終了日付を選択して下さい");
			frmKyanpen.selMonth_E.focus();
			return false;
		}
		if (frmKyanpen.selDate_E.value==""){
			alert("終了日付を選択して下さい");
			frmKyanpen.selDate_E.focus();
			return false;
		}
		//文字数チェック
		if (frmKyanpen.txtYear_E.value.length!=4){
			alert("終了年数が適切ではありません");
			frmKyanpen.txtYear_E.focus();
			return false;
		}
	}
	//日付妥当性チェック
	<% csChkDate "frmKyanpen.txtYear_S","frmKyanpen.selMonth_S","frmKyanpen.selDate_S" %>
	if (frmKyanpen.txtYear_E.value!=""){
		<% csChkDate "frmKyanpen.txtYear_E","frmKyanpen.selMonth_E","frmKyanpen.selDate_E" %>
	}

	//日付範囲チェック
	<% csDatecompare "frmKyanpen.txtYear_S","frmKyanpen.selMonth_S","frmKyanpen.selDate_S","frmKyanpen.txtYear_E","frmKyanpen.selMonth_E","frmKyanpen.selDate_E" %>
			
	//文字数チェック
	
	
	return true;
}
<% call csFuncIsBlank%>
<% call csFuncIsNumeric2%>
<% call csFuncToHankaku%>
<% call csFuncChkDate%>
<% call csFuncChkLength%>

//マイナス値チェック
function ChkMinus(xTxt){
	if (eval(xTxt.value) < 0){
		alert("マイナス値は入力できません");xTxt.focus();
		return false;}
	return true;
}

function asSetPhase(){
	<% select case request("hidSeniPhase")	%>
		<% case 1	'新規登録(ｷｬﾝﾍﾟｰﾝﾃﾞｰﾀ有)	%>
			frmKakunin.hidPhase.value=8
			frmKakunin.action='meisai.asp'
		<% case 2	'更新登録(ｷｬﾝﾍﾟｰﾝﾃﾞｰﾀ有)	%>
			frmKakunin.hidPhase.value=9
			frmKakunin.action='meisai.asp'
		<% case 5	'ｷｬﾝﾍﾟｰﾝﾃﾞｰﾀ無時	%>
			frmKakunin.hidPhase.value=<%=request("hidPhase")%>
			frmKakunin.action='meisai.asp'	
	<% end select	%>	
}

//-->
</script>
<%
	Dim agstrButtonname			'フォームボタン名(value)
	Dim apstrFromDate
	Dim apstrToDate
	Dim apstrselTaisyoNm
	Dim apSetteiTaisyo
	Dim apintHaihuKbn
	Dim apstrTirasiNm
	Dim kikan
	Dim agstrSessionID
	Dim agstrDateTime
	Dim agintSeniPhase			'販促ﾁﾗｼより遷移ﾌｪｰｽﾞ(0:ｷｬﾝﾍﾟｰﾝ商品設定 1:販促ﾁﾗｼ遷移(新規) 2:販促ﾁﾗｼ遷移(更新)  5:ｷｬﾝﾍﾟｰﾝ設定なし
	Dim agintPhase				'販促ﾁﾗｼﾌｪｰｽﾞ
	Dim agintKyanpenKaiheiFlg	'ｷｬﾝﾍﾟｰﾝ開閉ﾌﾗｸﾞ("":１回目 1:２回目以降)
	Dim aglngGyotaiCode			'業態コード
	Dim aglngTenpoCode			'店舗コード

	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrDateTime = request("hidDateTime")
	agintPhase = request("hidPhase")
	agintSeniPhase = request("hidSeniPhase")
	agintKyanpenKaiheiFlg=request("hidKyanpenKaiheiFlg")
	
	apSetteiTaisyo=request("hidSetteiTaisyo")
	if Request("hidPhase")<>7 then
		apstrFromDate=request("txtYear_S") & "年" & request("selMonth_S") & "月" & request("selDate_S") & "日 ～"
		if request("selMonth_E")<>"" then
			apstrToDate=request("txtYear_E") & "年" & request("selMonth_E") & "月" & request("selDate_E") & "日"
		else
			apstrToDate="99"
		end if
		apintHaihuKbn=request("hidrdoHaihuKbn")
		apstrTirasiNm=Request("hidTirasiNm")
		'Rev 9.6.25 
		'if request("selTaisyo")<>"" then
		'	apstrselTaisyoNm=split(request("hidselTaisyoNm"),",")
		'end if
		apstrselTaisyoNm = Trim(Request("hidselTaisyoNm"))
	else
		apstrFromDate=request("hidSyokiYear_S") & "年" & request("hidSyokiMonth_S") & "月" & request("hidSyokiDate_S") & "日 ～"
		if cint(request("hidSyokiMonth_E"))<>99 then
			apstrToDate=request("hidSyokiYear_E") & "年" & request("hidSyokiMonth_E") & "月" & request("hidSyokiDate_E") & "日"
		else
			apstrToDate="99"
		end if
		apintHaihuKbn=request("hidrdoHaihuKbn")
		'apstrselTaisyoNm=split(request("hidSyokiselTaisyo"),",")
		apstrselTaisyoNm=Trim(Request("hidselTaisyoNm"))
		apSetteiTaisyo=request("hidSyokiSetteiTaisyo")
		apstrTirasiNm=request("hidSyokiTirasiNm")
	end if
	
	'Rev 9.6.25
	if agintPhase = 7 or agintPhase = 9 then
		select case apSetteiTaisyo
		case 0
			aglngGyotaiCode = Trim(clng(Request("hidGTCode")))
			aglngTenpoCode = 0
		case 1
			aglngGyotaiCode = 0
			aglngTenpoCode = Trim(clng(Request("hidGTCode")))		
		case 2
			aglngGyotaiCode = 0
			aglngTenpoCode = 0		
		end select
	end if
	
	Select case agintPhase
	case 7
	'削除
		'データチェック
		if not afDeleteChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="580px">
			<tr align="center">
				<td align="center">
				<p><center><font color="red"><strong>以下の内容を削除しますか？</strong></font></center>
				<form action="meisai.asp" method="post" name="frmKakunin" target="fraMeisai">
				<input type="hidden" name="hidPhase" value="5">
					
		<%
		agstrButtonname = "削除"
		call asEdithtml
	case 8
	'登録
		'データチェック
		if request("hidSikibetuCd") <>"" then
			if not afTourokuChk then exit sub
		end if
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="580px">
			<tr align="center">
				<td align="center">
				<p><center><font color="red"><strong>以下の内容を登録しますか？</strong></font></center>
				<% if cint(agintSeniPhase)<>1 and cint(agintSeniPhase)<>3 then	%>
					<form action="meisai.asp" method="post" name="frmKakunin" target="fraMeisai">	
					<input type="hidden" name="hidPhase" value="3">
				<% else	%>
					<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai">	
					<input type="hidden" name="hidPhase" value="11">
				<% end if	%>
		<%
		agstrButtonname = "登録"
		call asEdithtml
	case 9
	'更新
		'データチェック
		if not afDeleteChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="580px">
			<tr align="center">
				<td align="center">
				<p><center><font color="red"><strong>以下の内容で更新しますか？</strong></font></center>
				<% if cint(agintSeniPhase)<>2 and cint(agintSeniPhase)<>4 then	%>
					<form action="meisai.asp" method="post" name="frmKakunin" target="fraMeisai">
					<input type="hidden" name="hidPhase" value="1">
				<% else	%>
					<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai">	
					<input type="hidden" name="hidPhase" value="10">
				<% end if	%>
		<%
		agstrButtonname = "更新"
		
		call asEdithtml
	case 10
	'ｷｬﾝﾍﾟｰﾝﾃﾞｰﾀ遷移(更新時)
		call asKoushinKyanpenHTML
		if agintKyanpenKaiheiFlg<>"1" then
			agintSeniPhase=2
			call asPopSakusei			
		end if
		
	case 11
	'ｷｬﾝﾍﾟｰﾝﾃﾞｰﾀ遷移(新規時)
		call asShinkiKyanpenHTML
		if agintKyanpenKaiheiFlg<>"1" then
			agintSeniPhase=1
			call asPopSakusei
		end if
	End select
End sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: データ確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 新規作成  by 田村
'*  更新履歴　: 2009/06/25 Rev 9.6.25 PF2次フェーズ対応 by 土井
'************************************************************************
Dim xIdx


	'HTML作成
	%>
	<table WIDTH="325px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="27px">
	    <td nowrap width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">識別番号</font>
	    </td>
		<% if Request("hidSikibetuCd")<>"" then	%>
			<td noWrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = Request("hidSikibetuCd") %></label>
		<% else	%>
			<td noWrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>****</label>
		<% end if	%>
			<input type="hidden" name="hidSikibetuCd" value="<% = Request("hidSikibetuCd") %>">
		</td>
	</tr>
	<tr height="27px">
	    <td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">チラシ名称</font>
	    </td>
	    <td width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apstrTirasiNm %></label>
			<input type="hidden" name="hidTirasiNm" value="<% =apstrTirasiNm %>">
		</td>
	</tr>
	<tr height="27px">
	    <td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">設定対象</font>
		</td>
	    <% select case cint(apSetteiTaisyo)	%>
			<% case "0"	%>
				<td noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>業態</label>
			<% case "1"	%>
				<td noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>店舗</label>
			<% case "2"	%>
				<td noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>全店舗</label>
		<% end select	%>
		</td>
	</tr>
<% select case cint(apSetteiTaisyo)	%>
	<% case 0	%>
		<tr>
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名</font>
			</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_FIELD %>" bordercolordark="<% = MASTER_TABLE_FIELD %>" bordercolorlight="<% = MASTER_TABLE_FIELD %>">
					<tr>
						<td width="245px" height="21px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=apstrselTaisyoNm%></label></td>
						<input type="hidden" name="hidGTCode" value="<%=aglngGyotaiCode%>">
					</tr>
				</table>
			</td>
		</tr>	
	<% case 1	%>
		<tr>
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名</font>
			</td>
			<td  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_FIELD %>" bordercolordark="<% = MASTER_TABLE_FIELD %>" bordercolorlight="<% = MASTER_TABLE_FIELD %>">
					<tr>
						<td width="245px" height="21px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=apstrselTaisyoNm%></label></td>
						<input type="hidden" name="hidGTCode" value="<%=aglngTenpoCode%>">
					</tr>
				</table>
			</td>
		</tr>	
	<% end select	%>	
		<tr height="20px">
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">期間</font>
			</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_FIELD %>" bordercolordark="<% = MASTER_TABLE_FIELD %>" bordercolorlight="<% = MASTER_TABLE_FIELD %>">
					<tr>
						<td noWrap width="245px" height="21px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apstrFromDate %></label>
						</td>
					</tr>
				<% if apstrToDate<>"99" then	%>
					<tr>
						<td noWrap width="245px" height="21px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apstrToDate  %></label>
						</td>
					</tr>
				<% end if	%>
				</table>
			</td>
		</tr>
			<input type="hidden" name="txtYear_S" value="<% = request("txtYear_S") %>">
			<input type="hidden" name="selMonth_S" value="<% = request("selMonth_S") %>">
			<input type="hidden" name="selDate_S" value="<% = request("selDate_S") %>">
			<input type="hidden" name="txtYear_E" value="<% = request("txtYear_E") %>">
			<input type="hidden" name="selMonth_E" value="<% = request("selMonth_E") %>">
			<input type="hidden" name="selDate_E" value="<% = request("selDate_E") %>">
			<input type="hidden" name="selTaisyo" value="<%=request("selTaisyo")%>">
			<input type="hidden" name="hidselTaisyoNm" value="<% = apstrselTaisyoNm%> ">
			<input type="hidden" name="hidselTaisyoCd" value="<% = request("hidselTaisyoCd")%> ">
			<input type="hidden" name="hidSetteiTaisyo" value="<% = apSetteiTaisyo%> ">
			<input type="hidden" name="hidCancelselTaisyoGyotaiCd" value="<%=request("hidCancelselTaisyoGyotaiCd")%>">
			<input type="hidden" name="hidCancelselTaisyoGyotaiNm" value="<%=request("hidCancelselTaisyoGyotaiNm")%>">
			<input type="hidden" name="hidCancelselTaisyoTenpoCd" value="<%=request("hidCancelselTaisyoTenpoCd")%>">
			<input type="hidden" name="hidCancelselTaisyoTenpoNm" value="<%=request("hidCancelselTaisyoTenpoNm")%>">
			<input type="hidden" name="hidCancelselKbn" value="<%=request("hidCancelselKbn")%>">
			<input type="hidden" name="hidSyokiselTaisyo" value="<%=request("hidSyokiselTaisyo")%>">
			<input type="hidden" name="hidSyokiSetteiTaisyo" value="<%=request("hidSyokiSetteiTaisyo")%>">
			<input type="hidden" name="hidSyokiselKbn" value="<%=request("hidSyokiselKbn")%>">
			<input type="hidden" name="hidSyokiTirasiKbn" value="<%=request("hidSyokiTirasiKbn")%>">
			<input type="hidden" name="hidSyokiYear_S" value="<%=request("hidSyokiYear_S")%>">
			<input type="hidden" name="hidSyokiMonth_S" value="<%=request("hidSyokiMonth_S")%>">
			<input type="hidden" name="hidSyokiDate_S" value="<%=request("hidSyokiDate_S")%>">
			<input type="hidden" name="hidSyokiYear_E" value="<%=request("hidSyokiYear_E")%>">
			<input type="hidden" name="hidSyokiMonth_E" value="<%=request("hidSyokiMonth_E")%>">
			<input type="hidden" name="hidSyokiDate_E" value="<%=request("hidSyokiDate_E")%>">
			<input type="hidden" name="hidSyokiTaisyoKbn" value="<%=request("hidSyokiTaisyoKbn")%>">
			<input type="hidden" name="hidSyokiTirasiNm" value="<%=request("hidSyokiTirasiNm")%>">
			<input type="hidden" name="hidFukusyaFlg" value="<%=request("hidFukusyaFlg")%>">
			<input type="hidden" name="hidSeniPhase" value="<% = request("hidSeniPhase")%>">
			<input type="hidden" name="hidDateTime" value="<% = request("hidDateTime")%>">	
			<input type="hidden" name="hidFukusyaTirasiCd" value="<%=request("hidFukusyaTirasiCd")%>">
			<input type="hidden" name="hidKyanpenTourokuFlg" value="<%=request("hidKyanpenTourokuFlg")%>">
			<input type="hidden" name="hidKyanpenKaiheiFlg" value="<%=agintKyanpenKaiheiFlg%>">
			<input type="hidden" name="hidGyotaiCd" value="<%=aglngGyotaiCode%>">
			<input type="hidden" name="hidTenpoCd" value="<%=aglngTenpoCode%>">
		<tr>	
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">配布区分</font></td>
			<% if apintHaihuKbn=0 then	%>
				<td noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>配布する</label>
			<% else	%>
				<td noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>配布しない</label>
			<% end if	%>
			<input type="hidden" name="hidrdoHaihuKbn" value="<% = Request("hidrdoHaihuKbn") %>">
			</td>
		</tr>
		<tr height="27px">
		    <td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">表示優先順位</font>
			</td>
			<td width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=Request("hidOrderby")%></label>
			<input type="hidden" name="hidOrderby" value="<%=Request("hidOrderby")%>">
			</td>
		</tr>
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
	<tr>
		<td align="center">
			<input type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="asSetPhase();frmKakunin.submit();" id="button1" name="button1"></td>
		<td align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="button2"></td>
	</table>
	<% if agstrButtonname = "削除" then %>
	<p><center><font color="red"><strong>※当ちらしに連携済みのキャンペーン商品、クーポンも同時に削除されます。</strong></font></center>
	<% end if %>
	</form></td></tr>
	</table>
	</body>
	</html>
<%
End sub
%>
<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 新規作成  by 田村
'*  更新履歴　: 2008/06/16 Rev 8.6.16 識別番号を自動採番から入力に変更 by 大庭
'************************************************************************

	afTourokuChk = true
	
	on error resume next
	
	'データベース接続
	if not(cfConnectDatabase) then
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red"><strong>データベースエラー(管理者に問い合わせてください)</strong></font>
				</center></td></tr>
			</table>
			</body>
		</html>
		<%
		exit function
	end if
	'データ重複チェック
	xStr ="select ﾁﾗｼ識別番号,ﾁﾗｼ名称 from M_販促ﾁﾗｼ" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and ﾁﾗｼ識別番号 = " & Request("hidSikibetuCd")
	select case request("hidSetteiTaisyo")
	case 0	'業態
		xStr = xStr & " and (業態CD=0 or (業態CD=" & clng(Request("hidselTaisyoCd")) & " and 店舗CD=0))"
	case 1	'店舗
		xStr = xStr & " and (店舗CD=0 or (業態CD=0 and 店舗CD=" & clng(Request("hidselTaisyoCd")) & "))"
	case 2	'全店
	end select
	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
			<center><font color="red" ><strong>ﾁﾗｼ識別番号「<% = Request("hidSikibetuCd") %>」はすでに登録されています</strong></font>
			<p>
			<% if cint(agintSeniPhase)<>1 and cint(agintSeniPhase)<>3 then	%>
				<form action="meisai.asp" method="post" name="frmKakunin" target="fraMeisai">	
				<input type="hidden" name="hidPhase" value="3">
			<% else	%>
				<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai">	
				<input type="hidden" name="hidPhase" value="11">
			<% end if	%>
						
				<input type="hidden" name="hidSikibetuCd" value="<% = Request("hidSikibetuCd") %>">
				<input type="hidden" name="hidTirasiNm" value="<% =apstrTirasiNm %>">
				<input type="hidden" name="txtYear_S" value="<% = request("txtYear_S") %>">
				<input type="hidden" name="selMonth_S" value="<% = request("selMonth_S") %>">
				<input type="hidden" name="selDate_S" value="<% = request("selDate_S") %>">
				<input type="hidden" name="txtYear_E" value="<% = request("txtYear_E") %>">
				<input type="hidden" name="selMonth_E" value="<% = request("selMonth_E") %>">
				<input type="hidden" name="selDate_E" value="<% = request("selDate_E") %>">
				<input type="hidden" name="selTaisyo" value="<%=request("selTaisyo")%>">
				<input type="hidden" name="hidselTaisyoNm" value="<% = request("hidselTaisyoNm")%> ">
				<input type="hidden" name="hidselTaisyoCd" value="<% = request("hidselTaisyoCd")%> ">
				<input type="hidden" name="hidSetteiTaisyo" value="<% = apSetteiTaisyo%> ">
				<input type="hidden" name="hidCancelselTaisyoGyotaiCd" value="<%=request("hidCancelselTaisyoGyotaiCd")%>">
				<input type="hidden" name="hidCancelselTaisyoGyotaiNm" value="<%=request("hidCancelselTaisyoGyotaiNm")%>">
				<input type="hidden" name="hidCancelselTaisyoTenpoCd" value="<%=request("hidCancelselTaisyoTenpoCd")%>">
				<input type="hidden" name="hidCancelselTaisyoTenpoNm" value="<%=request("hidCancelselTaisyoTenpoNm")%>">
				<input type="hidden" name="hidCancelselKbn" value="<%=request("hidCancelselKbn")%>">
				<input type="hidden" name="hidSyokiselTaisyo" value="<%=request("hidSyokiselTaisyo")%>">
				<input type="hidden" name="hidSyokiSetteiTaisyo" value="<%=request("hidSyokiSetteiTaisyo")%>">
				<input type="hidden" name="hidSyokiselKbn" value="<%=request("hidSyokiselKbn")%>">
				<input type="hidden" name="hidSyokiTirasiKbn" value="<%=request("hidSyokiTirasiKbn")%>">
				<input type="hidden" name="hidSyokiYear_S" value="<%=request("hidSyokiYear_S")%>">
				<input type="hidden" name="hidSyokiMonth_S" value="<%=request("hidSyokiMonth_S")%>">
				<input type="hidden" name="hidSyokiDate_S" value="<%=request("hidSyokiDate_S")%>">
				<input type="hidden" name="hidSyokiYear_E" value="<%=request("hidSyokiYear_E")%>">
				<input type="hidden" name="hidSyokiMonth_E" value="<%=request("hidSyokiMonth_E")%>">
				<input type="hidden" name="hidSyokiDate_E" value="<%=request("hidSyokiDate_E")%>">
				<input type="hidden" name="hidSyokiTaisyoKbn" value="<%=request("hidSyokiTaisyoKbn")%>">
				<input type="hidden" name="hidSyokiTirasiNm" value="<%=request("hidSyokiTirasiNm")%>">
				<input type="hidden" name="hidFukusyaFlg" value="<%=request("hidFukusyaFlg")%>">
				<input type="hidden" name="hidSeniPhase" value="<% = request("hidSeniPhase")%>">
				<input type="hidden" name="hidDateTime" value="<% = request("hidDateTime")%>">	
				<input type="hidden" name="hidFukusyaTirasiCd" value="<%=request("hidFukusyaTirasiCd")%>">
				<input type="hidden" name="hidKyanpenTourokuFlg" value="<%=request("hidKyanpenTourokuFlg")%>">
				<input type="hidden" name="hidKyanpenKaiheiFlg" value="<%=agintKyanpenKaiheiFlg%>">
				<input type="hidden" name="hidrdoHaihuKbn" value="<% = Request("hidrdoHaihuKbn") %>">
				<input type="hidden" name="hidOrderby" value="<% = Request("hidOrderby") %>">
				
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px"></form></center></td></tr>
			</table>
		</body>
		</html>
		<%
		exit function
	end if
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "afTourokuChk(kakunin.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red"><strong>データベースエラー(管理者に問い合わせてください)</strong></font>
				</center></td></tr>
			</table>
			</body>
		</html>
		<%
	end if
	'データベース接続解除
	call cfCloseDatabase
end function
%>

<%
function afDeleteChk()
'************************************************************************
'*  関数名　　: Sub afDeleteChk() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 新規作成  by 田村
'************************************************************************
	
	afDeleteChk = true
	
	on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red"><strong>データベースエラー(管理者に問い合わせてください)</strong></font>
				</center></td></tr>
			</table>
			</body>
		</html>
		<%
		exit function
	end if
	
	'データ削除チェック
	xStr ="select ﾁﾗｼ識別番号,ﾁﾗｼ名称 from M_販促ﾁﾗｼ" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and ﾁﾗｼ識別番号 = " & Request("hidSikibetuCd")
	xStr = xStr & " and 業態CD=" & aglngGyotaiCode & " AND 店舗CD=" & aglngTenpoCode	'Rev 9.6.25 add
	objRS.Open xStr,objConn
	if objRS.EOF then
		afDeleteChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red"><strong>識別番号「<% = Request("hidSikibetuCd") %>」は、ユーザにより<br>
				すでにデータが削除されています</strong></font>	</center></td></tr>
			</table>
			</body>
		</html>
		<%
		exit function
	end if
	if err<>0 then
		'メッセージ表示
		call csOutputLogTxt(Err.Number, "afDeleteChk(kakunin.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfe90")
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red" size="4"><strong>データベースエラー(管理者に問い合わせてください)</strong></font>
				</center></td></tr>
			</table>
			</body>
		</html>
		<%
	end if
	
	'データベース接続解除
	call cfCloseDatabase
end function
%>
<%
Sub asKoushinKyanpenHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinKyanpenHTML() 
'*  版数　　　: 001
'*  機能概要　: ｷｬﾝﾍﾟｰﾝ商品設定ﾎﾞﾀﾝ押下時
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 版数を001とする  by 田村
'************************************************************************
Dim xIdx
Dim xChk1
Dim xChk2

	if apstrToDate<>"99" then
		kikan = apstrFromDate & apstrToDate
	else
		kikan = apstrFromDate
	end if
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
	<td NOWRAP align="center">			
	<form action="kakunin.asp" method="post" name="frmKyanpen" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase">
	<table WIDTH="325px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">識別番号</font>
			</td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = Request("hidSikibetuCd") %>
			</td>
		</tr>
		<tr>
			<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">チラシ名称</font>
			</td>
			<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="hidTirasiNm" value="<%=request("hidTirasiNm")%>" style="HEIGHT: 22px; WIDTH: 463px" maxlength="50">
			</td>
		</tr>
	<tr>
	    <td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">設定対象</font>
		</td>
	    <% select case cint(apSetteiTaisyo)	%>
			<% case "0"	%>
				<td noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>業態</label>
			<% case "1"	%>
				<td noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>店舗</label>
			<% case "2"	%>
				<td noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>全店舗</label>
		<% end select	%>
		</td>
	</tr>
<% select case cint(apSetteiTaisyo)	%>
	<% case 0	%>
		<tr>
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名</font>
			</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_FIELD %>" bordercolordark="<% = MASTER_TABLE_FIELD %>" bordercolorlight="<% = MASTER_TABLE_FIELD %>">
					<tr>
						<td width="245px" height="21px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=apstrselTaisyoNm%></label></td>
					</tr>
				</table>
			</td>
		</tr>	
	<% case 1	%>
		<tr>
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名</font>
			</td>
			<td  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_FIELD %>" bordercolordark="<% = MASTER_TABLE_FIELD %>" bordercolorlight="<% = MASTER_TABLE_FIELD %>">
					<tr>
						<td width="245px" height="21px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=apstrselTaisyoNm%></label></td>
					</tr>
				</table>
			</td>
		</tr>	
	<% end select	%>	
		<tr height="20px">
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">期間</font>
			</td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" size="2">
						<input type="text" name="txtYear_S" value="<%=request("txtYear_S")%>" style="text-align:right; HEIGHT: 20px; WIDTH: 40px" maxlength="4">
						年&nbsp;
						<select name="selMonth_S" style="HEIGHT: 22px; WIDTH: 40px">
							<option value=""></option>
							<% for xIdx = 1 to 12	%>
								<% if (xIdx = cint(request("selMonth_S"))) then %>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<% end if %>		
							<% next %>
						</select>&nbsp;月&nbsp;
						<select name="selDate_S" style="HEIGHT: 22px; WIDTH: 40px">
							<option value=""></option>
							<% for xIdx = 1 to 31	%>
								<% if (xIdx = cint(request("selDate_S"))) then %>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<% end if %>		
							<% next %>
						</select>&nbsp;日 ～
					<br>
					<% if request("txtYear_E")<>"" then	%>
						<input type="text" name="txtYear_E" value="<%=request("txtYear_E")%>" style="text-align:right; HEIGHT: 20px; WIDTH: 40px" maxlength="4">
						年&nbsp;
						<select name="selMonth_E" style="HEIGHT: 22px; WIDTH: 40px">
							<option value=""></option>
							<% for xIdx = 1 to 12	%>
								<% if (xIdx = cint(request("selMonth_E"))) then %>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<% end if %>		
							<% next %>
						</select>&nbsp;月&nbsp;
						<select name="selDate_E" style="HEIGHT: 22px; WIDTH: 40px">
							<option value=""></option>
							<% for xIdx = 1 to 31	%>
								<% if (xIdx = cint(request("selDate_E"))) then %>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<% end if %>		
							<% next %>
						</select>&nbsp;日		
					<% else	%>
						<input type="text" name="txtYear_E" value="<%=request("txtYear_E")%>" style="text-align:right; HEIGHT: 20px; WIDTH: 40px">
						年&nbsp;
						<select name="selMonth_E" style="HEIGHT: 22px; WIDTH: 40px">
							<option value="<%=request("selMonth_E")%>"></option>
							<% for xIdx = 1 to 12	%>
								<option value="<%=xIdx%>"><%=xIdx%></option>
							<% next %>
						</select>&nbsp;月&nbsp;
						<select name="selDate_E" style="HEIGHT: 22px; WIDTH: 40px">
							<option value="<%=request("selDate_E")%>"></option>
							<% for xIdx = 1 to 31	%>
								<option value="<%=xIdx%>"><%=xIdx%></option>
							<% next %>							
						</select>&nbsp;日	
					<% end if	%>	
					</td>
		</tr>
			<input type="hidden" name="hidSikibetuCd" value="<%=Request("hidSikibetuCd")%>">
			<input type="hidden" name="selTaisyo" value="<%=request("selTaisyo")%>">
			<input type="hidden" name="hidselTaisyoNm" value="<% = apstrselTaisyoNm%> ">
			<input type="hidden" name="hidselTaisyoCd" value="<% = request("hidGTCode")%> ">
			<input type="hidden" name="hidTaisyoCd" value="<%=request("hidGTCode")%>">
			<input type="hidden" name="hidSetteiTaisyo" value="<% = apSetteiTaisyo%> ">
			<input type="hidden" name="hidCancelselTaisyoGyotaiCd" value="<%=request("hidCancelselTaisyoGyotaiCd")%>">
			<input type="hidden" name="hidCancelselTaisyoGyotaiNm" value="<%=request("hidCancelselTaisyoGyotaiNm")%>">
			<input type="hidden" name="hidCancelselTaisyoTenpoCd" value="<%=request("hidCancelselTaisyoTenpoCd")%>">
			<input type="hidden" name="hidCancelselTaisyoTenpoNm" value="<%=request("hidCancelselTaisyoTenpoNm")%>">
			<input type="hidden" name="hidCancelselKbn" value="<%=request("hidCancelselKbn")%>">
			<input type="hidden" name="hidSyokiselTaisyo" value="<%=request("hidSyokiselTaisyo")%>">
			<input type="hidden" name="hidSyokiSetteiTaisyo" value="<%=request("hidSyokiSetteiTaisyo")%>">
			<input type="hidden" name="hidSyokiselKbn" value="<%=request("hidSyokiselKbn")%>">
			<input type="hidden" name="hidSyokiTirasiKbn" value="<%=request("hidSyokiTirasiKbn")%>">
			<input type="hidden" name="hidSyokiYear_S" value="<%=request("hidSyokiYear_S")%>">
			<input type="hidden" name="hidSyokiMonth_S" value="<%=request("hidSyokiMonth_S")%>">
			<input type="hidden" name="hidSyokiDate_S" value="<%=request("hidSyokiDate_S")%>">
			<input type="hidden" name="hidSyokiYear_E" value="<%=request("hidSyokiYear_E")%>">
			<input type="hidden" name="hidSyokiMonth_E" value="<%=request("hidSyokiMonth_E")%>">
			<input type="hidden" name="hidSyokiDate_E" value="<%=request("hidSyokiDate_E")%>">
			<input type="hidden" name="hidSyokiTaisyoKbn" value="<%=request("hidSyokiTaisyoKbn")%>">
			<input type="hidden" name="hidSyokiTirasiNm" value="<%=request("hidSyokiTirasiNm")%>">
			<input type="hidden" name="hidFukusyaFlg" value="<%=request("hidFukusyaFlg")%>">
			<input type="hidden" name="hidSeniPhase" value="<% = request("hidSeniPhase")%>">
			<input type="hidden" name="hidDateTime" value="<% = request("hidDateTime")%>">	
			<input type="hidden" name="hidFukusyaTirasiCd" value="<%=request("hidFukusyaTirasiCd")%>">
			<input type="hidden" name="hidKyanpenTourokuFlg" value="<%=request("hidKyanpenTourokuFlg")%>">
			<input type="hidden" name="hidKyanpenKaiheiFlg" value="<%=agintKyanpenKaiheiFlg%>">
			<input type="hidden" name="hidGyotaiCd" value="<%=aglngGyotaiCode%>">
			<input type="hidden" name="hidTenpoCd" value="<%=aglngTenpoCode%>">
			<input type="hidden" name="hidGTCode" value="<%=Request("hidGTCode")%>">
			
		<tr>	
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">配布区分</font></td>
			<% if apintHaihuKbn=0 then	
				xChk1="checked"
				xChk2=""
			 else	
				xChk1=""
				xChk2="checked"
			 end if	%>
			<td width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="hidden" name="hidrdoHaihuKbn" value="<% = Request("hidrdoHaihuKbn") %>">
			<input type="radio" name="rdoHaihuKbn" value="0" <%=xChk1%> onclick="hidrdoHaihuKbn.value=this.value">配布する&nbsp;
			<input type="radio" name="rdoHaihuKbn" value="1" <%=xChk2%> onclick="hidrdoHaihuKbn.value=this.value">配布しない
			</td>
		</tr>
		<tr height="27px">
		    <td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">表示優先順位</font>
			</td>
			<td width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtOrderby" value="<%=request("hidOrderby")%>" style="HEIGHT: 22px; WIDTH: 80px; text-align: right" 
					maxlength="4" onchange="hidOrderby.value=this.value">
			<input type="hidden" name="hidOrderby" value="<%=Request("hidOrderby")%>">
			</td>
		</tr>
	</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="if (afChkKakunin(1)){parent.fraCommand.asWinClose();frmKyanpen.hidPhase.value=9;frmKyanpen.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
					<td align="center">
						<input type="button" value="ｷｬﾝﾍﾟｰﾝ商品設定" style="HEIGHT: 25px; WIDTH: 110px" onclick="afOpenSubWin();" id="button2" name="Kyanpenbtn"></td>
				</tr>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>

<%


end sub
%>

<%
Sub asShinkiKyanpenHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiKyanpenHTML() 
'*  版数　　　: 001
'*  機能概要　: ｷｬﾝﾍﾟｰﾝ商品設定ﾎﾞﾀﾝ押下時
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 版数を001とする  by 田村
'*  更新履歴　: 2009/06/25 Rev 9.6.25 PF2次フェーズ対応 by 土井
'************************************************************************
Dim xChk1
Dim xChk2
Dim xIdx

	if apstrToDate<>"99" then
		kikan = apstrFromDate & apstrToDate
	else
		kikan = apstrFromDate
	end if
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<body>
	<table align="center" height="100%" width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr align="center">
	<td NOWRAP align="center">			
	<form action="kakunin.asp" method="post" name="frmKyanpen" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase">
		<table WIDTH="580px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">識別番号</font>
			</td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="hidSikibetuCd" value="<%=request("hidSikibetuCd")%>" style="HEIGHT: 22px; WIDTH: 80px; text-align: right" maxlength="8">
			</td>
		</tr>
		<tr>
			<td height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">チラシ名称</font>
			</td>
			<td height="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="hidTirasiNm" value="<%=request("hidTirasiNm")%>" style="HEIGHT: 22px; WIDTH: 463px" maxlength="50">
			</td>
		</tr>
		<tr>
		    <td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">設定対象</font>
			</td>
			<% select case cint(apSetteiTaisyo)	%>
			<% case "0"	%>
				<td noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>業態</label>
			<% case "1"	%>
				<td noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>店舗</label>
			<% case "2"	%>
				<td noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>全店舗</label>
			<% end select	%>
			</td>
		</tr>
		<% select case cint(apSetteiTaisyo)	%>
		<% case 0	%>
		<tr>
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名</font>
			</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_FIELD %>" bordercolordark="<% = MASTER_TABLE_FIELD %>" bordercolorlight="<% = MASTER_TABLE_FIELD %>">
					<tr>
						<td width="245px" height="21px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=apstrselTaisyoNm%></label></td>
					</tr>
				</table>
			</td>
		</tr>	
		<% case 1	%>
		<tr>
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名</font>
			</td>
			<td  bgcolor="<% = MASTER_TABLE_FIELD %>">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_FIELD %>" bordercolordark="<% = MASTER_TABLE_FIELD %>" bordercolorlight="<% = MASTER_TABLE_FIELD %>">
					<tr>
						<td width="245px" height="21px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=apstrselTaisyoNm%></label></td>
					</tr>
				</table>
			</td>
		</tr>	
		<% end select	%>	
		<tr>
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">期間</font>
			</td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" size="2">
						<input type="text" name="txtYear_S" value="<%=request("txtYear_S")%>" style="text-align:right; HEIGHT: 20px; WIDTH: 40px" maxlength="4">
						年&nbsp;
						<select name="selMonth_S" style="HEIGHT: 22px; WIDTH: 40px">
							<option value=""></option>
							<% for xIdx = 1 to 12	%>
								<% if (xIdx = cint(request("selMonth_S"))) then %>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<% end if %>		
							<% next %>
						</select>&nbsp;月&nbsp;
						<select name="selDate_S" style="HEIGHT: 22px; WIDTH: 40px">
							<option value=""></option>
							<% for xIdx = 1 to 31	%>
								<% if (xIdx = cint(request("selDate_S"))) then %>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<% end if %>		
							<% next %>
						</select>&nbsp;日 ～
					<br>
					<% if request("txtYear_E")<>"" then	%>
						<input type="text" name="txtYear_E" value="<%=request("txtYear_E")%>" style="text-align:right; HEIGHT: 20px; WIDTH: 40px" maxlength="4">
						年&nbsp;
						<select name="selMonth_E" style="HEIGHT: 22px; WIDTH: 40px">
							<option value=""></option>
							<% for xIdx = 1 to 12	%>
								<% if (xIdx = cint(request("selMonth_E"))) then %>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<% end if %>		
							<% next %>
						</select>&nbsp;月&nbsp;
						<select name="selDate_E" style="HEIGHT: 22px; WIDTH: 40px">
							<option value=""></option>
							<% for xIdx = 1 to 31	%>
								<% if (xIdx = cint(request("selDate_E"))) then %>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<% end if %>		
							<% next %>
						</select>&nbsp;日		
					<% else	%>
						<input type="text" name="txtYear_E" value="<%=request("txtYear_E")%>" style="text-align:right; HEIGHT: 20px; WIDTH: 40px">
						年&nbsp;
						<select name="selMonth_E" style="HEIGHT: 22px; WIDTH: 40px">
							<option value="<%=request("selMonth_E")%>"></option>
							<% for xIdx = 1 to 12	%>
								<option value="<%=xIdx%>"><%=xIdx%></option>
							<% next %>
						</select>&nbsp;月&nbsp;
						<select name="selDate_E" style="HEIGHT: 22px; WIDTH: 40px">
							<option value="<%=request("selDate_E")%>"></option>
							<% for xIdx = 1 to 31	%>
								<option value="<%=xIdx%>"><%=xIdx%></option>
							<% next %>							
						</select>&nbsp;日	
					<% end if	%>	
					</td>
		</tr>
			<input type="hidden" name="hidselTaisyoNm" value="<% = apstrselTaisyoNm%> ">
			<input type="hidden" name="hidselTaisyoCd" value="<% = request("hidselTaisyoCd")%> ">
			<input type="hidden" name="hidTaisyoCd" value="<%=request("hidselTaisyoCd")%>">
			<input type="hidden" name="hidSetteiTaisyo" value="<% = apSetteiTaisyo%> ">
			<input type="hidden" name="hidCancelselTaisyoGyotaiCd" value="<%=request("hidCancelselTaisyoGyotaiCd")%>">
			<input type="hidden" name="hidCancelselTaisyoGyotaiNm" value="<%=request("hidCancelselTaisyoGyotaiNm")%>">
			<input type="hidden" name="hidCancelselTaisyoTenpoCd" value="<%=request("hidCancelselTaisyoTenpoCd")%>">
			<input type="hidden" name="hidCancelselTaisyoTenpoNm" value="<%=request("hidCancelselTaisyoTenpoNm")%>">
			<input type="hidden" name="hidCancelselKbn" value="<%=request("hidCancelselKbn")%>">
			<input type="hidden" name="hidSyokiselTaisyo" value="<%=request("hidSyokiselTaisyo")%>">
			<input type="hidden" name="hidSyokiSetteiTaisyo" value="<%=request("hidSyokiSetteiTaisyo")%>">
			<input type="hidden" name="hidSyokiselKbn" value="<%=request("hidSyokiselKbn")%>">
			<input type="hidden" name="hidSyokiTirasiKbn" value="<%=request("hidSyokiTirasiKbn")%>">
			<input type="hidden" name="hidSyokiYear_S" value="<%=request("hidSyokiYear_S")%>">
			<input type="hidden" name="hidSyokiMonth_S" value="<%=request("hidSyokiMonth_S")%>">
			<input type="hidden" name="hidSyokiDate_S" value="<%=request("hidSyokiDate_S")%>">
			<input type="hidden" name="hidSyokiYear_E" value="<%=request("hidSyokiYear_E")%>">
			<input type="hidden" name="hidSyokiMonth_E" value="<%=request("hidSyokiMonth_E")%>">
			<input type="hidden" name="hidSyokiDate_E" value="<%=request("hidSyokiDate_E")%>">
			<input type="hidden" name="hidSyokiTaisyoKbn" value="<%=request("hidSyokiTaisyoKbn")%>">
			<input type="hidden" name="hidSyokiTirasiNm" value="<%=request("hidSyokiTirasiNm")%>">
			<input type="hidden" name="hidFukusyaFlg" value="<%=request("hidFukusyaFlg")%>">
			<input type="hidden" name="hidSeniPhase" value="<% = request("hidSeniPhase")%>">
			<input type="hidden" name="hidDateTime" value="<% = request("hidDateTime")%>">	
			<input type="hidden" name="hidFukusyaTirasiCd" value="<%=request("hidFukusyaTirasiCd")%>">
			<input type="hidden" name="hidKyanpenTourokuFlg" value="<%=request("hidKyanpenTourokuFlg")%>">
			<input type="hidden" name="hidKyanpenKaiheiFlg" value="<%=agintKyanpenKaiheiFlg%>">
			<input type="hidden" name="hidGyotaiCd" value="<%=aglngGyotaiCode%>">
			<input type="hidden" name="hidTenpoCd" value="<%=aglngTenpoCode%>">
		<tr>	
			<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">配布区分</font></td>
			<% if apintHaihuKbn=0 then	
				xChk1="checked"
				xChk2=""
			 else	
				xChk1=""
				xChk2="checked"
			 end if	%>
			<td width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="radio" name="rdoHaihuKbn" value="0" <%=xChk1%> onclick="hidrdoHaihuKbn.value=this.value">配布する&nbsp;
			<input type="radio" name="rdoHaihuKbn" value="1" <%=xChk2%> onclick="hidrdoHaihuKbn.value=this.value">配布しない
			<input type="hidden" name="hidrdoHaihuKbn" value="<% = Request("hidrdoHaihuKbn") %>">
			</td>
		</tr>
		<tr>
		    <td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">表示優先順位</font>
			</td>
			<td width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtOrderby" value="<%=request("hidOrderby")%>" style="HEIGHT: 22px; WIDTH: 80px; text-align: right" 
					maxlength="4" onchange="hidOrderby.value=this.value">
			<input type="hidden" name="hidOrderby" value="<%=Request("hidOrderby")%>">
			</td>
		</tr>
	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
	<tr>
		<td>
			<input type="button" value="更新" name="koushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="if (afChkKakunin(0)){parent.fraCommand.asWinClose();frmKyanpen.hidPhase.value=8;frmKyanpen.submit();}" id="button1" name="button1"></td>
		<td>
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
		<td align="center">
			<input type="button" value="ｷｬﾝﾍﾟｰﾝ商品設定" style="HEIGHT: 25px; WIDTH: 110px" onclick="afOpenSubWin();" id="button2" name="Kyanpenbtn"></td>
	</table>
	</form>
	</td></tr>
	</table>
</body>
</html>

<%
end sub
%>

<%
Sub asPopSakusei()
'************************************************************************
'*  関数名　　: Sub asPopSakusei() 
'*  版数　　　: 001
'*  機能概要　: ｷｬﾝﾍﾟｰﾝ商品設定Pop立ち上げ
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 版数を001とする  by 田村
'************************************************************************
%>
<script Language="JavaScript">
<!--
// キャンペーン設定画面の開閉
	frmKyanpen.Kyanpenbtn.disabled=true
	frmKyanpen.hidKyanpenKaiheiFlg.value=1
	if (<%=agintSeniPhase%>=='1') {
		parent.fraCommand.asOpenSubWin(<%=agintSeniPhase%>,'<%=request("hidSikibetuCd")%>','<%=kikan%>','<%=request("hidTirasiNm")%>',0,'<%=request("hidselTaisyoCd")%>','<%=request("hidselTaisyoNm")%>','<%=apSetteiTaisyo%>','<%=agstrDateTime%>','<%=request("hidSetteiTaisyo")%>')
	} else {
		parent.fraCommand.asOpenSubWin(<%=agintSeniPhase%>,'<%=request("hidSikibetuCd")%>','<%=kikan%>','<%=request("hidTirasiNm")%>',0,'<%=request("hidGTCode")%>','<%=request("hidselTaisyoNm")%>','<%=apSetteiTaisyo%>','<%=agstrDateTime%>','<%=request("hidSetteiTaisyo")%>')	
	}
//-->
</script>
<%
end sub
%>

<script Language="JavaScript">
<!--
// キャンペーン設定画面オープン
function afOpenSubWin(){
	frmKyanpen.Kyanpenbtn.disabled=true
	if (<%=agintSeniPhase%>=='1') {
		//parent.fraCommand.asOpenSubWin(frmKyanpen.hidSeniPhase.value,'<%=request("hidSikibetuCd")%>','<%=kikan%>','<%=request("hidTirasiNm")%>',0,'<%=request("hidselTaisyoCd")%>','<%=request("hidselTaisyoNm")%>','<%=apSetteiTaisyo%>','<%=request("hidDateTime")%>','<%=request("hidSetteiTaisyo")%>')
		parent.fraCommand.asOpenSubWin(3,'<%=request("hidSikibetuCd")%>','<%=kikan%>','<%=request("hidTirasiNm")%>',0,'<%=request("hidselTaisyoCd")%>','<%=request("hidselTaisyoNm")%>','<%=apSetteiTaisyo%>','<%=request("hidDateTime")%>','<%=request("hidSetteiTaisyo")%>')
	} else {
		parent.fraCommand.asOpenSubWin(4,'<%=request("hidSikibetuCd")%>','<%=kikan%>','<%=request("hidTirasiNm")%>',0,'<%=request("hidGTCode")%>','<%=request("hidselTaisyoNm")%>','<%=apSetteiTaisyo%>','<%=request("hidDateTime")%>','<%=request("hidSetteiTaisyo")%>')
	}
}
//-->
</script>
