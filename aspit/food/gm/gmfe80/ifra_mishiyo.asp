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
'*  ファイル名  : ifra_mishiyo.asp
'*  機能概要    : 未使用店舗を表示
'*  備考        :
'*  更新履歴    : 2007/10/06 Ver 7.10.1 新規作成  by Iiduka
'*              : Rev 19.6.18  No.18_055  宅配システム軽減税率対応(s-888)  by 力久
'*              : Rev 21.12.27 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 23.5.19 メニューマスタ店舗設定より閉店店舗の除外 （help-9092） by 末永
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</HEAD>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//iframeの幅指定
function asHeightSet(){
var xHeight;
    var xhidCount = document.getElementById("hidCount");

	if(xhidCount.value == 0){
		parent.document.getElementById('ifra_Mishiyo').height='0px';
	}else{
		xHeight = xhidCount.value * 28 + 10;
		parent.document.getElementById('ifra_Mishiyo').height=xHeight;
	}
}
-->
</script>
<%
	Dim aglngKigyoCd		    '企業コード
	Dim agintGyotaiCd		    '業態CD
	Dim agintMenuCd             'ﾒﾆｭｰCD
	Dim agstrMenu()             '未使用ﾒﾆｭｰ配列
	Dim agintMenuCnt            '未使用ﾒﾆｭｰ配列数
	Dim agstrMishiyoData        '未使用ﾒﾆｭｰデータ(CD)
	Dim agstrMishiyoNm          '未使用ﾒﾆｭｰデータ(名称)
	Dim agintMishiyoDataCnt     '未使用ﾒﾆｭｰデータ総数
	
	call asMain
	'データベース接続解除
	call cfCloseDatabase

sub asMain
'************************************************************************
'*  関数名　  : sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  備考　　　:
'*  更新履歴  : 2007/10/06 Ver 7.10.1 新規作成  by Iiduka
'*            : Rev 23.5.19 メニューマスタ店舗設定より閉店店舗の除外 （help-9092） by 末永
'************************************************************************
Dim xIdx

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'引継ぎ情報取得
	aglngKigyoCd = Session("wk_ComCD")				'企業コード
	agintGyotaiCd = Request("intGyotaiCd")			'業態CD
	agintMenuCd = Request("intMenuCd")			    'ﾒﾆｭｰCD
	
	agintMishiyoDataCnt = 0
	if Request("hidMishiyoCount")="" then
		if (Request("hidPhase")="1" or Request("hidPhase")="2" or  Request("hidPhase")="4") _
		   and agintMenuCd = "" then
			agintMenuCnt = 0
		else
			Dim xstrBaseDate
			xstrBaseDate = cfSetDatetime()
	
			'【店舗未使用ﾒﾆｭｰ取得】
			xStr = " SELECT M_店舗.店舗名称,M_店舗未使用ﾒﾆｭｰ.店舗CD FROM M_店舗未使用ﾒﾆｭｰ with(nolock)"
			xStr = xStr & " LEFT JOIN M_店舗 with(nolock)"
			xStr = xStr & " ON M_店舗未使用ﾒﾆｭｰ.企業CD=M_店舗.企業CD"
			xStr = xStr & " AND M_店舗未使用ﾒﾆｭｰ.店舗CD=M_店舗.店舗CD"
			xStr = xStr & " LEFT JOIN M_店舗詳細 with(nolock)" 
			xStr = xStr & " ON M_店舗.企業CD = M_店舗詳細.企業CD"
			xStr = xStr & " AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
			xStr = xStr & " LEFT JOIN M_企業修正 with(nolock)"
			xStr = xStr & " ON M_店舗.企業CD = M_企業修正.企業CD"
			xStr = xStr & " WHERE M_店舗.企業CD = " & aglngKigyoCd
			xStr = xStr & " AND M_店舗.業態CD = " & agintGyotaiCd
			xStr = xStr & " AND M_店舗未使用ﾒﾆｭｰ.ﾒﾆｭｰCD = " & agintMenuCd
		    xStr = xStr & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xStr = xStr & " ELSE '9999/99/99' END)>='" & xstrBaseDate & "'"
			xStr = xStr & " ORDER BY M_店舗未使用ﾒﾆｭｰ.店舗CD"

			select case cfMkArraySearchData(xStr,agintMenuCnt,agstrMenu,false)
			case SQL_NG
			'DBエラー時処理
				call csOutputLogTxt(err.number, "asMain(ifra_Mishiyo.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
				call asDisplayMsg(99)
				exit sub
			end select
			
			if Request("hidChgFlg") = "1" then
				for xIdx = 0 to agintMenuCnt - 1
					if IsNull(agstrMenu(1,xIdx)) = false then
						if agintMishiyoDataCnt = 0 then
							agstrMishiyoData = agstrMenu(1,xIdx)
							agstrMishiyoNm = agstrMenu(0,xIdx)
						else
							agstrMishiyoData = agstrMishiyoData & "," &agstrMenu(1,xIdx)
							agstrMishiyoNm = agstrMishiyoNm & "," &agstrMenu(0,xIdx)
						end if
						agintMishiyoDataCnt = agintMishiyoDataCnt + 1
					end if
				next
			end if
		end if
	else '1度登録あり
		if Request("hidMishiyoCount")="0" then
			agintMenuCnt = 0
		else
			'【店舗名称取得】
			xStr = " SELECT 店舗名称 FROM M_店舗"
			xStr = xStr & " WHERE M_店舗.企業CD = " & aglngKigyoCd
			xStr = xStr & " AND M_店舗.店舗CD in(" & Request("hidMishiyoData") & ")"
			xStr = xStr & " ORDER BY 店舗CD"

			select case cfMkArraySearchData(xStr,agintMenuCnt,agstrMenu,false)
			case SQL_NG
			'DBエラー時処理
				call csOutputLogTxt(err.number, "asMain(ifra_Mishiyo.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
				call asDisplayMsg(99)
				exit sub
			end select
		end if
	end if

	'iframe作成
	call asCreateHTML()

end sub
%>
<%
sub asCreateHTML()
'************************************************************************
'*  関数名      : sub asCreateHTML() 
'*  機能概要    : 詳細HTML作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2007/10/06 Ver 7.10.1 新規作成  by Iiduka
'*              : Rev 19.6.18  No.18_055  宅配システム軽減税率対応(s-888)  by 力久
'*              : Rev 21.12.27 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim xIdx

%>
<html>
	<body bgcolor="<%=MASTER_TABLE_FIELD%>" onload="asHeightSet();<%if Request("hidChgFlg") = 1 then%>parent.asSetMishiyo(<%=agintMenuCnt%>,'<%=agstrMishiyoData%>','<%=agstrMishiyoNm%>',<%=agintMishiyoDataCnt%>);<%end if%>">
	<table ALIGN="left" BORDER="1" CELLSPACING="0" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		
			<tr height="26px">
				<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left"  style="width:114px;" rowspan="<%=agintMenuCnt%>">
				<font color="white">未使用店舗</font></td>
			
				<% for xIdx = 0 to agintMenuCnt-1 
					if xIdx <> 0 then%>
					<tr height="26px">
				<%  end if %>	
				<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" width="550px">
				<%=agstrMenu(0,xIdx)%>
				</td></tr>
				<% next %>	
	</table>
	<input name="hidCount" id="hidCount" type="hidden" value="<%=agintMenuCnt%>">
	</body>
</html>
<%end sub%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/10/02 Ver 7.10.1 新規作成  by Iiduka
'************************************************************************
	%>
	
	<script Language="JavaScript">
	<!--
		parent.location.href="meisai.asp?hidPhase=6&hidMsgNo=<%=apintMsgCd%>";
	-->
	</script>
	<% 

End sub
%>