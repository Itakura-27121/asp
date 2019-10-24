<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : Koushin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 登録住所を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/07/30 Rev 7.7.30 新規作成  by 大庭
'*  更新履歴　　　: 2007/09/19 Rev 7.9.19  ｢ｴﾘｱ｣｢地域｣｢配達予測時間｣機能追加 by 大庭
'*  更新履歴　　　: 2008/08/18 Rev 8.1.18  ﾊﾞｸﾞ対応（meisai.aspはkoushin.aspからsubmitに変更） by 大庭
'*  更新履歴　　　: 2009/07/23 Rev 9.7.23  CSVダウンロード処理を追加 by 鈴木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</HEAD>
<SCRIPT Language="JavaScript">
<!--
	history.forward();	//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
<%
	
	Dim aglngKigyoCD   '企業CD
	Dim agintTenpoCD   '店舗CD
	Dim agstrUserId    'ﾕｰｻﾞID
	Dim apSysTime      'システム日付
	Dim apAreaCd       'エリアCD
	dim apChiikiCd     '地域CD

	Dim agintCnt       '明細表示件数
	Dim agarrMeisai()  '明細データ格納テーブル	

	'明細データ用配列 INDEX
	Const COL_AREACD  = 0
	Const COL_CHIIKICD  = 1
	Const COL_ZIPCD  = 2
	Const COL_KEN  = 3	
	Const COL_SHI = 4
	Const COL_CHOIKINM  = 5
	Const COL_CHIIKINM  = 6
	Const COL_CHIIKIKANA  = 7
	Const COL_SETAISU  = 8
	Const COL_TIME  = 9
	Const COL_KITEI  = 10
	Const COL_AREANM  = 11

	call asMain
%>
<%
Sub asMain()
'************************************************************************
'*  関数名　　　  : asMain
'*  版数　　　　　: 001
'*  機能概要　　　: 登録住所を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/07/30 Ver 7.7.30 新規作成  by 大庭
'*  更新履歴　　　: 2007/09/19 Ver 7.9.19  ｢ｴﾘｱ｣｢地域｣｢配達予測時間｣機能追加 by 大庭
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCD = Session("wk_ComCd")		'企業CD
	agintTenpoCD = request("hidTenpoCd")	'店舗CD
	agstrUserId  = Session("LogonID")		'ﾕｰｻﾞID
	apSysTime    = cfSetDatetime			'システム日付
	
	'hidPhase 【 0=初回(表示のみ); 1=追加ボタン押下時; 2=更新ボタン押下時 】
	select case request("hidPhase")
		
		case 0	
	
			'表示データ抽出
			if not (afGetAddr()) then exit sub       
			if agintCnt <> 0 then
				call asEditHtml()
			else
				call asMsgHtml(0) '明細データ無し
			end if
	
	
		case 1
		
			'DB接続
			if cfConnectDatabase=false then
				call asMsgHtml(SQL_NG)
				exit sub
			end if
			objConn.BeginTrans
			
			'★更新時
			if  request("hidKoushinFlg") = "1" then
				'更新処理
				if not (afUpd())then exit sub
			else
			
			apAreaCd = 0
			apChiikiCd = 0
			
			'★登録時
				'データ存在チェック
				select case afchkData()
					case SQL_SUCCESS
						'重複エラーメッセージ
						call asMsgHtml(2)
						exit sub
					case SQL_DATA_NONE	
						'無→追加処理
						if not (afIns()) then exit sub       
					case SQL_NG
						exit sub
				end select
			end if
			
			'[ｴﾘｱ] ｾﾚｸﾄﾎﾞｯｸｽ値
			if request("selArea") <> "NEW" then
				'[新規登録]以外→更新処理
				if not (afUpdArea()) then exit sub
			else
				'[新規登録]    →追加処理
				if not (afInsArea()) then exit sub
			end if
			
			'ｺﾐｯﾄ
			objConn.CommitTrans
			call cfCloseDatabase
			
			asMsgHtml(77)  '空html
			

		case 2
			'DB接続
			if cfConnectDatabase=false then
				call asMsgHtml(SQL_NG)
				exit sub
			end if
			objConn.BeginTrans
			
			'規定値更新
			if not (afUpdKitei()) then exit sub
			'データ削除 
			if not (afDel()) then exit sub
			
			'ｺﾐｯﾄ
			objConn.CommitTrans
			call cfCloseDatabase
			
			
			'表示データ抽出
			if not (afGetAddr()) then exit sub       
			if agintCnt <> 0 then
				call asEditHtml()
			else
				call asMsgHtml(0) '明細データ無し
			end if
			
		case 3
			asMsgHtml(77)  '空html
		
		case 4
			'CSVファイルダウンロード処理
			Call afCsvDownload()
		
	end select
	
	


end sub
%>
<%
function afchkData()
'************************************************************************
'*  関数名　　: Sub afchkData() 
'*  版数　　　: 001
'*  機能概要　: データ存在チェック
'*  備考　　　:
'*  戻り値    : 成功:true　エラー時:false
'*　引数      : 無し
'*  更新履歴　: 2002/01/30 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2007/07/30 Ver 7.7.30 「町域名」登録機能追加  by 大庭
'*  更新履歴　: 2007/09/19 Ver 7.9.19  ｢ｴﾘｱ｣｢地域｣｢配達予測時間｣機能追加 by 大庭
'************************************************************************
Dim xSql
	afchkData = false
	
	on error resume next
	
	xSql = "select 地域CD from M_店舗住所"
	xSql = xSql & " where 企業CD = "& aglngKigyoCD
	xSql = xSql & "	  and 店舗CD = "& agintTenpoCD
	xSql = xSql & "   and 地域CD = "& request("txtChiikiCd") 
	
	select case cfGetSearchData(xSql,apChiikiCd,false)
	case SQL_SUCCESS 
		'データが既に存在
		afchkData = SQL_SUCCESS
	case SQL_DATA_NONE
		'データが無し
		afchkData = SQL_DATA_NONE
	case SQL_NG			
		call asMsgHtml(SQL_NG)
		call csOutputLogTxt(err.number, "afchkData(Koushin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf830")
		afchkData = SQL_NG
	end select

end function 
%>
<%
function afIns()
'************************************************************************
'*  関数名　　: Sub afIns() 
'*  版数　　　: 001
'*  機能概要　: データ登録
'*  備考　　　:
'*  戻り値    : 成功:true　エラー時:false
'*　引数      : 無し
'*  更新履歴　: 2007/09/19 Ver 7.9.19 新規作成　 by 大庭
'*  更新履歴　: 2007/09/19 Ver 7.9.19  ｢ｴﾘｱ｣｢地域｣｢配達予測時間｣機能追加 by 大庭
'************************************************************************
Dim xSql
Dim xRcdCount '処理件数

	afIns = false

	On Error Resume Next
			
	'データ登録処理	
	xSql = "insert into M_店舗住所"
	xSql = xSql & " (企業CD, 店舗CD, ｴﾘｱCD, 地域CD, 郵便番号,"
	xSql = xSql & " 都道府県名, 市区町村名, 町域名, 地域名称, 地域ｶﾅ名称,"
	xSql = xSql & " 世帯数, 配達予測時間, 規定ﾌﾗｸﾞ, ﾕｰｻﾞID, 更新日付)"
	xSql = xSql & " values ("
	xSql = xSql &   aglngKigyoCD & "," &  agintTenpoCD & "," & request("txtAreaCd") & ","
	xSql = xSql &   request("txtChiikiCd") & ",'" & request("txtZip") & "',"
	xSql = xSql & "'" & request("txtKen") & "','" & request("txtShi") & "'," 
	xSql = xSql & "'" & request("txtChoiki") & "','" & request("txtChiikiNm") & "',"
	xSql = xSql & "'" & request("txtChiikiKana") & "'," & request("txtSetaisu") & ","
	xSql = xSql &	request("txtTime") & ", 0,  '" & agstrUserId & "', '" & apSysTime & "')"

	objConn.EXECUTE xSql,xRcdCount
	If Err=0 Then'成功
		call csInsLog(1,xSql,xRcdCount,Err.number,Err.description,false)
	else
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		call asMsgHtml(SQL_NG)
		call cfCloseDatabase 
		call csOutputLogTxt(err.number, "afIns(Koushin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf830")
		call csInsLog(1,xSql,0,Err.number,Err.description,false)
		exit function
	end if
	
	afIns = true
	
end function
%>
<%
function afUpd()
'************************************************************************
'*  関数名　      : afUpd
'*  版数　　　　　: 001
'*  機能概要　　　: データ更新
'*  備考　　　　　:
'*  戻り値		　: 成功:true　エラー時:false
'*　引数      　　: 無し
'*  更新履歴　	　: 2007/09/19 Ver 7.9.19 新規作成　 by 大庭
'*  更新履歴　　　: 2007/09/19 Ver 7.9.19  ｢ｴﾘｱ｣｢地域｣｢配達予測時間｣機能追加 by 大庭
'************************************************************************
Dim xSql
Dim xRcdCount

	afUpd = false
	
	On Error Resume Next
	
	xSql = "update M_店舗住所 set"
	xSql = xSql & "  ｴﾘｱCD = "       & request("txtAreaCd")      
	xSql = xSql & ", 郵便番号 = '"   & request("txtZip") & "'"
	xSql = xSql & ", 都道府県名 = '" & request("txtKen") & "'"
	xSql = xSql & ", 市区町村名 = '" & request("txtShi") & "'"
	xSql = xSql & ", 町域名 = '"     & request("txtChoiki") & "'"
	xSql = xSql & ", 地域名称 = '"   & request("txtChiikiNm") & "'"
	xSql = xSql & ", 地域ｶﾅ名称 = '" & request("txtChiikiKana") & "'"
	xSql = xSql & ", 世帯数 = "      & request("txtSetaisu")
	xSql = xSql & ", 配達予測時間 = "& request("txtTime") 
	xSql = xSql & ", ﾕｰｻﾞID = '"     & agstrUserId & "'"
	xSql = xSql & ", 更新日付 = '"   & apSysTime & "'"
	xSql = xSql & " where 企業CD = " & aglngKigyoCD
	xSql = xSql & "   and 店舗CD = " & agintTenpoCD
	xSql = xSql & "   and 地域CD = " & request("txtChiikiCd")
	
	objConn.EXECUTE xSql,xRcdCount
	If Err=0 Then'成功
		call csInsLog(1,xSql,xRcdCount,Err.number,Err.description,false)
	else
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		call asMsgHtml(SQL_NG)
		call cfCloseDatabase 
		call csOutputLogTxt(err.number, "afUpd(Koushin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf830")
		call csInsLog(1,xSql,0,Err.number,Err.description,false)
		exit function
	end if
	
	afUpd = true

end function
%>
<%
function afInsArea()
'************************************************************************
'*  関数名　　: Sub afInsArea() 
'*  版数　　　: 001
'*  機能概要　: エリアデータ登録
'*  備考　　　:
'*  戻り値    : 成功:true　エラー時:false
'*　引数      : 無し
'*  更新履歴　: 2007/09/19 Ver 7.9.19 新規作成　 by 大庭
'************************************************************************
Dim xSql
Dim xRcdCount '処理件数

	afInsArea = false

	'データ重複チェック
	xSql = "select ｴﾘｱCD from M_ｴﾘｱ"
	xSql = xSql & " where 企業CD = "& aglngKigyoCD
	xSql = xSql & "	  and 店舗CD = "& agintTenpoCD
	xSql = xSql & "   and ｴﾘｱCD  = "& request("txtAreaCd") 

	select case cfGetSearchData(xSql,apAreaCd,false)
	case SQL_SUCCESS 
		'データが既に存在→処理を抜ける
		call asMsgHtml(1)
		exit function
	case SQL_DATA_NONE
	case SQL_NG			
		call asMsgHtml(SQL_NG)
		call csOutputLogTxt(err.number, "afInsArea(Koushin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf830")
		exit function
	end select

	On Error Resume Next
	
	'データ登録処理	
	xSql = "insert into M_ｴﾘｱ"
	xSql = xSql & " (企業CD, 店舗CD, ｴﾘｱCD, ｴﾘｱ名称, ﾕｰｻﾞID, 更新日付)"
	xSql = xSql & " values ("
	xSql = xSql &   aglngKigyoCD & "," &  agintTenpoCD & "," 
	xSql = xSql &   request("txtAreaCd") & ",'" & request("txtAreaNm") & "',"
	xSql = xSql & "'" & agstrUserId & "', '" & apSysTime & "')"

	objConn.EXECUTE xSql,xRcdCount
	If Err=0 Then'成功
		call csInsLog(1,xSql,xRcdCount,Err.number,Err.description,false)
	else
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		call asMsgHtml(SQL_NG)
		call cfCloseDatabase 
		call csOutputLogTxt(err.number, "afInsArea(Koushin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf830")
		call csInsLog(1,xSql,0,Err.number,Err.description,false)
		exit function
	end if
	
	afInsArea = true
	
end function
%>
<%
function afUpdArea()
'************************************************************************
'*  関数名　      : afUpdArea
'*  版数　　　　　: 001
'*  機能概要　　　: エリアデータ更新
'*  引数		  : 無し
'*  戻り値        : 成功:true　エラー時:false
'*  備考　　　　　:
'*  更新履歴　	　: 2007/09/19 Ver 7.9.19 新規作成　 by 大庭
'************************************************************************
Dim xSql
Dim xRcdCount

	afUpdArea = false
	
	'ｴﾘｱ名 変更無し→処理を抜ける
	if mid(request("selArea"),5,len(request("selArea"))) = request("txtAreaNm") then
		afUpdArea = true
		exit function
	end if
	
	On Error Resume Next
	
	'M_ｴﾘｱ更新
	xSql = "update M_ｴﾘｱ set"
	xSql = xSql & "  ｴﾘｱ名称 = '"    & request("txtAreaNm") & "'"
	xSql = xSql & ", ﾕｰｻﾞID = '"     & agstrUserId & "'"
	xSql = xSql & ", 更新日付 = '"   & apSysTime & "'"
	xSql = xSql & " where 企業CD = " & aglngKigyoCD
	xSql = xSql & "   and 店舗CD = " & agintTenpoCD
	xSql = xSql & "   and ｴﾘｱCD  = " & request("txtAreaCd")
	
	objConn.EXECUTE xSql,xRcdCount
	If Err=0 Then'成功
		call csInsLog(1,xSql,xRcdCount,Err.number,Err.description,false)
	else
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		call asMsgHtml(SQL_NG)
		call cfCloseDatabase 
		call csOutputLogTxt(err.number, "afUpdArea(Koushin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf830")
		call csInsLog(1,xSql,0,Err.number,Err.description,false)
		exit function
	end if
	
	afUpdArea = true

end function
%>
<%
function afGetAddr()
'************************************************************************
'*  関数名　      : afGetAddr
'*  版数　　　　　: 001
'*  機能概要　　　: 登録住所の抽出
'*  戻り値        : 成功:true　エラー時:false
'*  備考　　　　　:
'*  更新履歴　　　: 2007/07/30 Ver 7.7.30 新規作成  by 大庭
'*  更新履歴　　　: 2007/09/19 Ver 7.9.19  ｢ｴﾘｱ｣｢地域｣｢配達予測時間｣機能追加 by 大庭
'************************************************************************
Dim xSql

	afGetAddr = false
	
	xSql =  "select M_店舗住所.ｴﾘｱCD,"
	xSql = xSql & " M_店舗住所.地域CD,"
	xSql = xSql & " M_店舗住所.郵便番号,"
	xSql = xSql & " M_店舗住所.都道府県名,"
	xSql = xSql & " M_店舗住所.市区町村名,"
	xSql = xSql & " M_店舗住所.町域名,"
	xSql = xSql & " M_店舗住所.地域名称,"
	xSql = xSql & " M_店舗住所.地域ｶﾅ名称,"
	xSql = xSql & " M_店舗住所.世帯数,"
	xSql = xSql & " M_店舗住所.配達予測時間,"
	xSql = xSql & " M_店舗住所.規定ﾌﾗｸﾞ,"
	xSql = xSql & " M_ｴﾘｱ.ｴﾘｱ名称 "
	xSql = xSql & " from M_店舗住所"
	xSql = xSql & " left join M_ｴﾘｱ"
	xSql = xSql & "  on  M_ｴﾘｱ.企業CD = M_店舗住所.企業CD"
	xSql = xSql & "  and M_ｴﾘｱ.店舗CD = M_店舗住所.店舗CD"
	xSql = xSql & "  and M_ｴﾘｱ.ｴﾘｱCD  = M_店舗住所.ｴﾘｱCD"
	xSql = xSql & " where M_店舗住所.企業CD = " & aglngKigyoCD
	xSql = xSql & "  and  M_店舗住所.店舗CD = " & agintTenpoCD
	xSql = xSql & " order by M_店舗住所.ｴﾘｱCD,M_店舗住所.地域CD"
	
	select case cfMkArraySearchData(xSql,agintCnt,agarrMeisai,true)
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetAddr(Koushin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf830")
		call asMsgHtml(SQL_NG)
		exit function
	end select

	afGetAddr = true
	
end function
%>
<%
sub asEditHtml()
'************************************************************************
'*  関数名　      : asEditHtml
'*  版数　　　　　: 001
'*  機能概要　　　: 登録住所を表示
'*  備考　　　　　:
'*  戻り値   　　 : 成功:true　エラー時:false
'*　引数      　　: 無し
'*  更新履歴　　　: 2007/07/30 Ver 001 新規作成  by 大庭
'*  更新履歴　　　: 2007/09/19 Ver 002 ｢ｴﾘｱ｣｢地域｣｢配達予測時間｣機能追加 by 大庭
'*  更新履歴　　　: 2009/07/23 Ver 003 CSVダウンロード処理を追加 by 鈴木
'************************************************************************
Dim xIdx
Dim xOldArea
Dim xPrm

%>
<BODY onload="//parent.fraList.frmMeisai.submit()">

<FORM action="Koushin.asp" method="post" name="frmKoushin" target="fraKoushin">
	<!--処理ボタン(上部)-->
	<TABLE width="600px" align="center" height="35px" border="0">
	<TR>
		<TD align="center" style="width:50%;">
			<INPUT type="button" value="更新" name="btnUpd" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="if (jfAskUpd()){frmKoushin.hidPhase.value=2;frmKoushin.submit();}">
		</TD>
		<TD align="center" style="width:50%;">
			<INPUT type="button" value="CSVﾀﾞｳﾝﾛｰﾄﾞ" name="btnCsv" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=4;frmKoushin.submit();">
		</TD>
	</TR>
	</TABLE>
	<!--地域名一覧-->
	<TABLE width="600px" align="center" border="1" cellpadding="0" cellspacing="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR height="22px">
		<TD align="center" bgcolor=<% = MASTER_TABLE_TITLE %> width="10%">
			<FONT color="white">地域CD</FONT>
		</TD>
		<TD align="center" bgcolor=<% = MASTER_TABLE_TITLE %> width="11%">
			<FONT color="white">郵便番号</FONT>
		</TD>
		<TD align="center" bgcolor=<% = MASTER_TABLE_TITLE %> >
			<FONT color="white">町域名（地域名）</FONT>
		</TD>
		<TD align="center" bgcolor=<% = MASTER_TABLE_TITLE %> width="10%">
			<FONT color="white">世帯数</FONT>
		</TD>
		<TD align="center" bgcolor=<% = MASTER_TABLE_TITLE %> width="8%">
			<FONT color="white">配達</FONT>
		</TD>
		<TD align="center" bgcolor=<% = MASTER_TABLE_TITLE %> width="8%">
			<FONT color="white">規定値</FONT>
		</TD>
		<TD align="center" bgcolor=<% = MASTER_TABLE_TITLE %> width="8%">
			<FONT color="white">削除</FONT>
		</TD>
	</TR>
<%For xIdx = 0 To UBound(agarrMeisai,2)%>
	<!--ｴﾘｱ名-->
	<%If CInt(xOldArea) <> CInt(agarrMeisai(COL_AREACD,xIdx)) Or xIdx = 0 Then %>
	<TR height="22px">
		<TD bgcolor=#ffcc00 colspan="7">
			&nbsp;ｴﾘｱ： <%=agarrMeisai(COL_AREACD,xIdx)%>&nbsp;&nbsp;<%=agarrMeisai(COL_AREANM,xIdx)%>
		</TD>
	</TR>
	<%xOldArea = agarrMeisai(COL_AREACD,xIdx)%>
	<%End If%>
	<!--明細-->
	<TR height="22px">
		<TD align="right" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<%=agarrMeisai(COL_CHIIKICD,xIdx)%>&nbsp;
			<INPUT type="hidden" name="hidChiikiCd<%=xIdx%>" value=<%=agarrMeisai(COL_CHIIKICD,xIdx)%>>
		</TD>
		<TD bgcolor=<% = MASTER_TABLE_FIELD %>>
			&nbsp;<%=agarrMeisai(COL_ZIPCD,xIdx)%>
			<INPUT type="hidden" name="hidZipCd<%=xIdx%>" value=<%=agarrMeisai(COL_ZIPCD,xIdx)%>>
		</TD>
		<TD bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;
			<%
			'javascript:afDataSend()のﾊﾟﾗﾒｰﾀ用文字列作成
				xPrm = "'"& agarrMeisai(COL_ZIPCD,xIdx) &"','"& agarrMeisai(COL_KEN,xIdx) &"',"
				xPrm = xPrm & "'"&  agarrMeisai(COL_SHI,xIdx) &"','"& agarrMeisai(COL_CHOIKINM,xIdx) &"',"	
				xPrm = xPrm & agarrMeisai(COL_AREACD,xIdx) &",'"& agarrMeisai(COL_AREANM,xIdx) &"',"
				xPrm = xPrm & agarrMeisai(COL_CHIIKICD,xIdx) &",'"& agarrMeisai(COL_CHIIKINM,xIdx) &"',"
				xPrm = xPrm & "'"& agarrMeisai(COL_CHIIKIKANA,xIdx) &"',"& agarrMeisai(COL_SETAISU,xIdx) &","
				xPrm = xPrm & agarrMeisai(COL_TIME,xIdx)
			%>			
			<A href="javascript:afDataSend(<%=xPrm%>)">
				<%If agarrMeisai(COL_CHOIKINM,xIdx) = agarrMeisai(COL_CHIIKINM,xIdx) then %>
				<%=agarrMeisai(COL_CHOIKINM,xIdx)%>
				<%Else%>
				<%=agarrMeisai(COL_CHOIKINM,xIdx)%>（<%=agarrMeisai(COL_CHIIKINM,xIdx)%>）
				<%End If%>
			</A>
		</TD>
		<TD align="right" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<%If Len(agarrMeisai(COL_SETAISU,xIdx))>3 Then%>
			<%=Left(agarrMeisai(COL_SETAISU,xIdx),Len(agarrMeisai(COL_SETAISU,xIdx))-3) & "," & Right(agarrMeisai(COL_SETAISU,xIdx),3) %>&nbsp;
			<%Else%>
			<%=agarrMeisai(COL_SETAISU,xIdx)%>&nbsp;
			<%End If%>
		</TD>
		<TD align="right" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<%=agarrMeisai(COL_TIME,xIdx)%>&nbsp;
		</TD>
		<TD align="center" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<%If agarrMeisai(COL_KITEI,xIdx) = "1" Then%>
			<INPUT type="radio" name="chkKitei" value="<%=xIdx%>" checked>
			<INPUT type="hidden" name="hidKitei" value="<%=xIdx%>">
			<%Else%>
			<INPUT type="radio" name="chkKitei" value="<%=xIdx%>" >
			<%End If%>
		</TD>
		<TD ALIGN="center" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<INPUT type="checkbox" name="chkDelate<%=xIdx%>" >
		</TD>
	</TR>
<%Next%>
	</TABLE>
	<!--処理ボタン(下部)-->
	<TABLE width="600px" align="center" height="35px" border="0">
	<TR>
		<TD align="center">
			<INPUT type="button" value="更新" name="btnUpd" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="if (jfAskUpd()){frmKoushin.hidPhase.value=2;frmKoushin.submit();}">
		</TD>
		<TD align="center" style="width:50%;">
			<INPUT type="button" value="CSVﾀﾞｳﾝﾛｰﾄﾞ" name="btnCsv" style="HEIGHT: 25px; WIDTH: 85px" 
				onclick="frmKoushin.hidPhase.value=4;frmKoushin.submit();">
		</TD>
	</TR>
	</TABLE>
	
	<INPUT type="hidden" name="hidTenpoCD" value="<%=agintTenpoCD%>">	
	<INPUT type="hidden" name="hidPhase"   value= 2 >
	<INPUT type="hidden" name="hidCnt"     value="<%=agintCnt%>">
</FORM>


</BODY>
</HTML>

<SCRIPT language="JavaScript">
<!--
	
// 町域名リンククリック時
function afDataSend(xZip,xKen,xShi,xChoiki,xAreaCd,xAreaNm,xChiikiCd,xChiikiNm,xChiikiKana,xSetaisu,xTime){
	
	//if (parent.fraMeisai.frmKoushin.hidDispFlg.value=="1"){
		
		parent.fraMeisai.frmKoushin.txtZip.value = xZip;
		parent.fraMeisai.frmKoushin.txtKen.value = xKen;
		parent.fraMeisai.frmKoushin.txtShi.value = xShi;
		parent.fraMeisai.frmKoushin.txtChoiki.value = xChoiki;
		parent.fraMeisai.frmKoushin.selArea.value= xAreaCd;
		parent.fraMeisai.frmKoushin.txtAreaCd.value = xAreaCd;
		parent.fraMeisai.frmKoushin.txtAreaNm.value = xAreaNm;
		parent.fraMeisai.frmKoushin.txtChiikiCd.value = xChiikiCd;
		parent.fraMeisai.frmKoushin.txtChiikiNm.value = xChiikiNm;
		parent.fraMeisai.frmKoushin.txtChiikiKana.value = xChiikiKana;
		parent.fraMeisai.frmKoushin.txtSetaisu.value = xSetaisu;
		parent.fraMeisai.frmKoushin.txtTime.value = xTime;
		parent.fraMeisai.frmKoushin.txtChiikiCd.disabled = true;			
	//}else{

		//alert("読込中のため、操作をお待ちください。")
	//}
}

// 更新ボタン押下時
function jfAskUpd(){
	if (confirm("更新しますか?")==false){return false;}
	return true;
}

-->
</SCRIPT>
<%
End Sub
%>

<%
function afUpdKitei()
'************************************************************************
'*  関数名　      : afUpdKitei
'*  版数　　　　　: 001
'*  機能概要　　　: データ更新処理（規定値の更新）
'*  戻り値        : 成功:true　エラー時:false
'*  備考　　　　　:
'*  更新履歴　　　: 2007/07/30 Ver 7.7.30 新規作成  by 大庭
'*  更新履歴　　　: 2007/09/19 Ver 7.9.19  ｢ｴﾘｱ｣｢地域｣｢配達予測時間｣機能追加 by 大庭
'************************************************************************
Dim xintKitei
Dim xSql
Dim xRcdCount
Dim xYubin
Dim xChoiki	
	
	afUpdKitei = false
	
	On Error Resume Next
	
	'規定値ラジオボタンのvalue値取得	
	xintKitei = request("chkKitei")  
	
	'規定値チェック変更無しの場合、処理を抜ける
	if xintKitei = request("hidKitei") then 
		afUpdKitei = true
		exit function
	end if
	
	'一旦規定ﾌﾗｸﾞを0に更新
	xSql = "update M_店舗住所 set 規定ﾌﾗｸﾞ=0"
	xSql = xSql & " where 企業CD  = " & aglngKigyoCD 
	xSql = xSql & "   and 店舗CD  = " & agintTenpoCD
	xSql = xSql & "   and 規定ﾌﾗｸﾞ= 1"

	objConn.EXECUTE xSql,xRcdCount
	If Err=0 Then'成功
		call csInsLog(1,xSql,xRcdCount,Err.number,Err.description,false)
	else
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		call cfCloseDatabase 
		call csOutputLogTxt(err.number, "afUpdKitei(Koushin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf830")
		call csInsLog(1,xSql,0,Err.number,Err.description,False)	
		call asMsgHtml(SQL_NG)
		exit function
	end if

	'チェックされたラジオボタンを登録
	if xintKitei <> "" then
		xSql = "update M_店舗住所 set 規定ﾌﾗｸﾞ=1"
		xSql = xSql & " where 企業CD = " & aglngKigyoCD 
		xSql = xSql & "   and 店舗CD = " & agintTenpoCD
		xSql = xSql & "   and 地域CD = " & request("hidChiikiCd" & xintKitei)
	
		objConn.EXECUTE xSql,xRcdCount
		If Err=0 Then'成功
			call csInsLog(1,xSql,xRcdCount,Err.number,Err.description,False)
		else
			'ﾛｰﾙﾊﾞｯｸ
			objConn.RollbackTrans
			call cfCloseDatabase 
			call csOutputLogTxt(err.number, "afUpdKitei(Koushin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf830")
			call csInsLog(1,xSql,0,Err.number,Err.description,False)	
			call asMsgHtml(SQL_NG)
			exit function
		end if	
	end if 
	
	afUpdKitei = true

end function
%>

<%
function afDel()
'************************************************************************
'*  関数名　      : afDel
'*  版数　　　　　: 001
'*  機能概要　　　: データ削除処理
'*  戻り値        : 成功:true　エラー時:false
'*  備考　　　　　:
'*  更新履歴　　　: 2007/07/30 Ver 7.7.30  新規作成  by 大庭
'*  更新履歴　　　: 2007/09/19 Ver 7.9.19  ｢ｴﾘｱ｣｢地域｣｢配達予測時間｣機能追加 by 大庭
'************************************************************************	
	Dim apstrKen()
	Dim xIdx
	Dim xSql
	Dim xRcdCount
	
	afDel = false
	
	On Error Resume Next
	
	'表示データ件数分ループ
	for xIdx = 0 to  request("hidCnt") -1

		'「削除」チェック時→DELETE
		if request("chkDelate" & xIdx) = "on" then
			xSql = "delete from M_店舗住所 "
			xSql = xSql & " where 企業CD = " & aglngKigyoCD 
			xSql = xSql & "   and 店舗CD = " & agintTenpoCD
			xSql = xSql & "   and 地域CD = " & request("hidChiikiCd" & xIdx)

			objConn.EXECUTE xSql,xRcdCount
			If Err=0 Then'成功
				call csInsLog(1,xSql,xRcdCount,Err.number,Err.description,False)
			else
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				call cfCloseDatabase 
				call csOutputLogTxt(err.number, "afDel(Koushin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf830")
				call csInsLog(1,xSql,0,Err.number,Err.description,False)	
				call asMsgHtml(SQL_NG)
				exit function
			end if	
		end if		
	next
		
	afDel = true
	
end function
%>

<%
Sub afCsvDownload()
'************************************************************************
'*  関数名　      : afCsvDownload
'*  版数　　　　　: 001
'*  機能概要　　　: CSVダウンロード処理
'*  戻り値        : 
'*  備考　　　　　:
'*  更新履歴　　　: 2009/07/23 Ver 001 版数を001とする by 鈴木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xstrLine
	Dim xBuffer
	Dim xintDataNum		'データ件数
	Dim xarrDataTbl()	'データ配列
	Dim xstrFilePath	'ファイルパス名
	Dim xobjFileSystem	'FileSystemObject
	Dim xobjTextStream	'TextStreamオブジェクト
	Dim xobjBASP		'BASPオブジェクト
	
On Error Resume Next
	
	'ファイル名称設定
	xstrFilePath = ""
	xstrFilePath = xstrFilePath & RPT_OUTPUT_PATH
	xstrFilePath = xstrFilePath & "\"
	xstrFilePath = xstrFilePath & Format(Now(),"yyyymmdd") & Format(Now(),"hhnnss") & SESSION.SessionID & ".csv"
	
	'データ取得
	xSql = ""
	xSql = xSql & "SELECT 企業CD"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , ｴﾘｱCD"
	xSql = xSql & "     , 地域CD"
	xSql = xSql & "     , 郵便番号"
	xSql = xSql & "     , 都道府県名"
	xSql = xSql & "     , 市区町村名"
	xSql = xSql & "     , 町域名"
	xSql = xSql & "     , 地域名称"
	xSql = xSql & "     , 地域ｶﾅ名称"
	xSql = xSql & "     , 世帯数"
	xSql = xSql & "     , 配達予測時間"
	xSql = xSql & "     , 規定ﾌﾗｸﾞ"
	xSql = xSql & "     , 更新日付"
	xSql = xSql & "  FROM M_店舗住所"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCD
	xSql = xSql & "   AND 店舗CD = " & agintTenpoCD
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       ｴﾘｱCD"
	xSql = xSql & "     , 地域CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintDataNum, xarrDataTbl, True)
		Case SQL_DATA_NONE
			Call asMsgHtml(0)
			Exit Sub
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afCsvDownload(Koushin.asp):" & err.Description & "【SQL】" & xSql, "Error","gmf830")
			Call asMsgHtml(SQL_NG)
			Exit Sub
	End Select
	
	'▼▼▼ ファイルシステムオブジェクト作成
	Set xobjFileSystem = Server.CreateObject("Scripting.FileSystemObject")
	
	'▽▽▽ ファイルオープン
	Application.Lock
    Set xobjTextStream = xobjFileSystem.OpenTextFile(xstrFilePath, 8, True, 0)
	
	'CSVファイルにデータ書込み
	'ヘッダ行
	xobjTextStream.WriteLine "企業CD,店舗CD,ｴﾘｱCD,地域CD,郵便番号,都道府県名,市区町村名,町域名,地域名称,地域ｶﾅ名称,世帯数,配達予測時間,規定ﾌﾗｸﾞ,更新日付,"
	'取得データを順次書込み
	For xIdx = 0 To (xintDataNum - 1)
		xstrLine = ""
		For xJdx = 0 To 13
			xstrLine = xstrLine & xarrDataTbl(xJdx, xIdx) & ","
		Next
		xobjTextStream.WriteLine xstrLine
	Next
	
	'△△△ ファイル解放
    Application.Unlock
    xobjTextStream.Close
    Set xobjTextStream = Nothing
    
    'エラーチェック
    If Err.number <> 0 Then
		Call csOutputLogTxt(Err.number, "afCsvDownload(Koushin.asp):" & Err.Description & "【SQL】" & xSql, "Error","gmf830")
		Call asMsgHtml(3)
		Exit Sub
    End If
    
    '▽▽▽ BASPオブジェクト作成
    Set xobjBASP = Server.CreateObject("BASP21")
    xBuffer = xobjBASP.BinaryRead(xstrFilePath)
    
    'ファイルダウンロード開始
    Response.Buffer = TRUE
	Response.Clear
	If InStr(Request.ServerVariables("HTTP_USER_AGENT"), " MSIE 5.5;") > 0 Then
	'IE 5.5 の場合の回避策
		Response.ContentType = "application/octet-stream-dummy"
	Else
	'その他のブラウザ
		Response.ContentType = "application/octet-stream"
	End If
	Response.AddHeader "Content-Disposition","attachment;filename=店舗住所.csv"
	Response.BinaryWrite xBuffer
	
	'ファイルの削除
	xobjFileSystem.deleteFile xstrFilePath
    
    '△△△ BASPオブジェクト解放
    Set xobjBASP = Nothing
    
    'バッファクリア
    Response.Flush 
	Response.Clear
    
    '▲▲▲ ファイルシステムオブジェクト解放
    Set xobjFileSystem = Nothing
    
    'エラーチェック
    If Err.number <> 0 Then
		Call csOutputLogTxt(Err.number, "afCsvDownload(Koushin.asp):" & Err.Description & "【SQL】" & xSql, "Error","gmf830")
		Call asMsgHtml(3)
		Exit Sub
    End If
	
End Sub
%>

<%
Sub asMsgHtml(pMsg)
'************************************************************************
'*  関数名　　: Sub asMsgHtml() 
'*  版数　　　: 001
'*  機能概要　: メッセージ表示用HTML文作成
'*  引数　　　: メッセージ内容
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/07/30 Ver 7.7.30 新規作成  by 大庭
'************************************************************************
	Dim xMsg
	
	select case pMsg
	case 0
		xMsg = "データが登録されていません。"
	case 1
		xMsg = "エリアCD 【 " & apAreaCd & " 】 は既に登録されています。"
	case 2
		xMsg = "地域CD 【 " & apChiikiCd & " 】 は既に登録されています。"
	case 3
		xMsg = "CSVファイル作成に失敗しました。"
	case 77
		xMsg = ""
	case else
		xMsg = "処理がタイムアウトになりました時間をおいて再度実行してください"
	end select	

	'HTML作成

  if pMsg = 77  then %>
    <body onload="parent.fraList.frmMeisai.submit()">
<%else%>
    <body>
<%end if%>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
			<strong><font color="red"><%=xMsg%></font></strong>
			</CENTER>
			</td>
		</tr>
	</table>
	</body>
	</html>
<%
end sub
%>