<%@ Language=VBScript %>
<% Option Explicit %>
<% 
'************************************************************************
'*  ファイル名　  : popmeisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 業者食材一覧を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/12/03 Ver 8.12.3 新規作成 by 山村
'*  　　　　　　　: 2010/09/09 Ver 10.9.9 新規フラグ設定値変更 by 樋野
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../../food/common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../../common/ss_fm.css">

<script Language="JavaScript">
<!--
	history.forward(); 
-->
</script>
</head>

<%

    Dim apintLogonIDCd      'ログインID
	
	Dim apintKigyoCd		'企業CD
	Dim apintShinkiFlg      '新規=0;既存=1 
		
	Dim apstrMailWaitTbl()	'送信待ちメール格納ﾃｰﾌﾞﾙ
	Dim apintMailWaitCnt    '送信待ちメール件数
	
	Dim apstrMailAddrTbl()	'送信待ちアドレス格納ﾃｰﾌﾞﾙ
	Dim apintMailAddrCnt    '送信待ちアドレス件数	

	Dim apstrTeikeiBunTbl()	'定型文格納ﾃｰﾌﾞﾙ
	Dim apintTeikeiBunCnt	'定型文件数

	Dim afDelNum		    '削除行No
    Dim hidUpdFlg           '更新判定フラグ
    Dim apintNewFlg         '新規フラグ
  
	'メイン
	call Main
	
sub Main()

	'セッションの値設定
	call cfSessionSet

	'セッションチェック
	if not cfSessionChk then exit sub

    apintKigyoCd=Session("wk_ComCD")   '企業コード
    apintLogonIDCd=Session("LogonID")  'ログインID
    hidUpdFlg = Session("hidUpdFlg")   'メール送信アップデートフラグ
    afDelNum = request("hidDelNum")    '削除行No
	
	'DB接続
	if cfConnectDatabase = false then
		exit sub
	end if

	'新規フラグ設定項目判定
	if Not (afNewFlgChk()) then
		exit sub
	end if    

	select case request("hidUpdFlg") 
	
	'★表示
	case "0" 
	
        if afDelNum <> "" then
	    '行削除処理
            objConn.BeginTrans	
	        if Not (afDelMailSend(afDelNum)) then
		        exit sub
	        end if    
            objConn.CommitTrans
        end if

        if request("hidAddFlg")=1 then
 	    
            objConn.BeginTrans	
            '行追加処理
	        if Not (afInsMailSend()) then
		        exit sub
	        end if  
	        'メールアドレス更新
	        if Not (afUpdMailAddress()) then
		        exit sub
	        end if 	            
            objConn.CommitTrans
        end if
      
	    'メール送信待ちデータ取得
	    if Not (afGetMailWaitData()) then
		    exit sub
	    end if
	
	    'メールアドレスデータ取得
	    if Not (afGetMailAddress()) then
		    exit sub
	    end if
	
	    '定型文データ取得
	    if Not (afGetTeikeiBunData()) then
		    exit sub
	    end if
	
	    'HTML作成
	    call asEditHTML
	
	    '★メール送信ボタン押下
	case "1" 

		objConn.BeginTrans
		
	    'メールアドレス更新
	    if Not (afUpdMailAddress()) then
		    exit sub
	    end if		
 	    
 	    'メールファイル登録処理
	    if Not (afInsMailFile()) then
		    exit sub
	    end if    

 	    'メール送信待ちリスト更新(送信待ちフラグ0→1)
	    if Not (afUpdMailSend()) then
		    exit sub
	    end if    
		objConn.CommitTrans

	    'HTML作成(送信完了メッセージ表示)
	    call asMailSendEndHTML

	end select

	'DBクローズ
	call cfCloseDatabase 	
	
end sub
%>


<%
function afNewFlgChk()
'************************************************************************
'*  関数名　　: function afNewFlgChk() 
'*  版数　　　: 001
'*  機能概要　: 新規フラグ設定項目判定
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2010/09/09 Ver 10.9.9 新規作成 by 樋野
'************************************************************************
Dim xSql                 'SQL文
Dim apintNewFlgChkCnt	'データ格納テーブル件数
Dim apintNewFlgChkTbl()	'データ格納テーブル

afNewFlgChk = false

	apintNewFlg = 1		'新規登録フラグ   
    
	'SQL作成
	xSql = "SELECT 企業CD FROM M_業者企業食材 "
	xSql = xSql & "where 業者CD=" & apintKigyoCd   
	xSql = xSql & "  AND 業者食材CD='" & request("hidShokuzaiCd") & "'"
	
	'SQL実行
	select case cfMkArraySearchData(xSql,apintNewFlgChkCnt,apintNewFlgChkTbl,false)			
	case SQL_NG
	    'エラー
	    call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
	    call csOutputLogTxt(err.number, "afNewFlgChk(popmail.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		exit function	
	end select
	
	'既にデータが存在する場合は新規フラグは0
	if apintNewFlgChkCnt > 0 then
		apintNewFlg = 0
	end if
	
afNewFlgChk = true

end function

%>

<%
function afGetMailWaitData()
'************************************************************************
'*  関数名　　: function afGetMailWaitData() 
'*  版数　　　: 001
'*  機能概要　: メール送信待ちデータを取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/03 Ver 8.12.3 新規作成 by 山村
'************************************************************************
Dim xSql

afGetMailWaitData = false

	xSql = "SELECT FD_メール送信リスト.業者名称,"
	xSql = xSql & " FD_メール送信リスト.業者食材CD,"
	xSql = xSql & " FD_メール送信リスト.業者食材名称,"
	xSql = xSql & " FD_メール送信リスト.業者CD,"
	xSql = xSql & " FD_メール送信リスト.KeyCD"
	xSql = xSql & " FROM FD_メール送信リスト "
	xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	xSql = xSql & " AND ユーザID = '" & apintLogonIDCd & "'"
	xSql = xSql & " AND 送信フラグ = '0' "

	select case cfMkArraySearchData(xSql,apintMailWaitCnt,apstrMailWaitTbl,false)

	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'検索データ総数設定
		apintMailWaitCnt = 0
		call asMsgHTML("メール送信待ちデータがありません。")
		exit function
	case SQL_NG
	'エラー
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afGetMailWait(popmail.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		exit function

	end select	

afGetMailWaitData = true

end function
%>
<%
function afGetMailAddress()
'************************************************************************
'*  関数名　　: function afGetMailAddress() 
'*  版数　　　: 001
'*  機能概要　: メールアドレス取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/03 Ver 8.12.3 新規作成 by 大庭
'************************************************************************
Dim xSql

afGetMailAddress = false

	xSql = "SELECT distinct FD_メール送信リスト.業者CD, FD_メール送信リスト.業者名称,"
	xSql = xSql & "case when FD_メール送信リスト.送信先ﾒｰﾙｱﾄﾞﾚｽ is null or FD_メール送信リスト.送信先ﾒｰﾙｱﾄﾞﾚｽ = ''  "
	xSql = xSql & "		then M_仕入先.FDB担当窓口メールアドレス else FD_メール送信リスト.送信先ﾒｰﾙｱﾄﾞﾚｽ end  "
	xSql = xSql & "from M_仕入先 "
	xSql = xSql & "INNER JOIN FD_メール送信リスト "
	xSql = xSql & "   ON M_仕入先.仕入先CD = FD_メール送信リスト.業者CD"
	xSql = xSql & " WHERE FD_メール送信リスト.企業CD = " & apintKigyoCd
	xSql = xSql & "   AND FD_メール送信リスト.ユーザID = '" & apintLogonIDCd & "'"
	xSql = xSql & "   AND FD_メール送信リスト.送信フラグ = '0' "	

	select case cfMkArraySearchData(xSql,apintMailAddrCnt,apstrMailAddrTbl,false)

	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'検索データ総数設定
		apintMailWaitCnt = 0
		call asMsgHTML("メール送信待ちデータがありません。")
		exit function
	case SQL_NG
	'エラー
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afGetMailAddress(popmail.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		exit function

	end select	

afGetMailAddress = true

end function
%>

<%
function afGetTeikeiBunData()
'************************************************************************
'*  関数名　　: function afGetTeikeiBunData() 
'*  版数　　　: 001
'*  機能概要　: 定型分データを取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/03 Ver 8.12.3 新規作成 by 山村
'************************************************************************
Dim xSql

afGetTeikeiBunData = false

	xSql = "SELECT M_FDBメール送信定型文.定型文ID,"
	xSql = xSql & " M_FDBメール送信定型文.定型文 "
	xSql = xSql & " FROM M_FDBメール送信定型文 "
	xSql = xSql & " ORDER BY 定型文ID "

	select case cfMkArraySearchData(xSql,apintTeikeiBunCnt,apstrTeikeiBunTbl,false)

	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'検索データ総数設定
		apintmailWaitCnt = 0
		call asMsgHTML("定型文データがありません。")
		exit function
	case SQL_NG
	'エラー
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afGetTeikeiBunData(popmail.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		exit function

	end select	

afGetTeikeiBunData = true

end function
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
'*  更新履歴　: 2008/12/03 Ver 8.12.3 新規作成 by 山村
'************************************************************************
	Dim xIdx
	Dim xRowIdx	
	Dim xDisable
	Dim xTeikeiBunSel
	Dim xTeikeiBunTextarea
	Dim arrTeikeiBunSel()

%>
	<body>
	<form action="popmail.asp" method="post" name="frmPopMail" target="fraPopMail">
 	<br>
    <table WIDTH="900px" ALIGN="center" frame="void" bordercolor="black">
        <TR>
				<td ALIGN="right" WIDTH="16%">
					<input type='text' name='txtHinmoku' bordercolor="black" style='WIDTH:100%;font-weight:bold;border:black 1px single;' value='メール送信待ちリスト' maxlength="100" READONLY>
				</td>		
            <TD WIDTH="84%"></TD>
        </TR>
    </table>
	<br>
	<table id="Meisaitbl" WIDTH="900px" bgcolor="white"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="black">
<!--ﾍｯﾀﾞｰ-->
		<tr class="tdHead" align="center">
			<td WIDTH="16%"><font color="white">業者名称</font></td>
			<td WIDTH="16%"><font color="white">業者食材コード</font></td>
			<td WIDTH="53%"><font color="white">業者食材名称</font></td>
			<td width="15%" ><font color="white">送信リストから削除</font></td>
		</tr>

	<% 	'★明細行数分表示 %>
		
		<% for xRowIdx = 0 to apintMailWaitCnt - 1 %>

			<tr bgcolor="white" height"25px" align="center">

				<td ALIGN="right" >
					<input type='text' name='txtGyoushaName<%= xRowIdx %>' style='WIDTH:100%;border:none;background-color:white;' 
					       value='<%=apstrMailWaitTbl(0,xRowIdx)%>' maxlength="100" READONLY>
				</td>		
				<td ALIGN="right">
					<input type='text' name='txtShokuzaiCd<%= xRowIdx %>' style='WIDTH:100%;border:none;background-color:white;' 
					       value='<%=apstrMailWaitTbl(1,xRowIdx)%>' maxlength="100" READONLY>
				</td>		
				<td ALIGN="right">
					<input type='text' name='txtShokuzaiName<%= xRowIdx %>' style='WIDTH:100%;border:none;background-color:white;' 
					       value='<%=apstrMailWaitTbl(2,xRowIdx)%>' maxlength="100" READONLY>
				</td>		
                <td align="center" rowspan="1" WIDTH=20% rowspan="1">
				    <input type="button" value="削除" style="Width:95px;background-color:tomato;color:white" id="btnSelMaker" name="rstSelMaker" 
					       onclick="afSubmit(0,<%= xRowIdx %>);">
		        </td>				
			</tr>	
	                <input type="hidden" name="hidShokuzaiCd<%= xRowIdx %>" value='<%=apstrMailWaitTbl(1,xRowIdx)%>'>
	                <input type="hidden" name="hidGyoushaCd<%= xRowIdx %>" value='<%=apstrMailWaitTbl(3,xRowIdx)%>'>
					<input type="hidden" name="hidKeyCd<%= xRowIdx %>" value='<%=apstrMailWaitTbl(4,xRowIdx)%>'>
		<% next %>

		<input type="hidden" name="hidRowCount" value=<%=apintMailWaitCnt%>>
     </table>
 	 <br>
	<table id="Meisaitbl" WIDTH="900px" bgcolor="white"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="black">
<!--定型分-->
<%
 	       '定型文格納配列に"自由入力"用に要素を追加
 	       ReDim Preserve apstrTeikeiBunTbl(1,apintTeikeiBunCnt)	
           if request("hidTeikeiBunSel")="" then
            
                xTeikeiBunSel = apstrTeikeiBunTbl(0,0)
                xTeikeiBunTextarea = apstrTeikeiBunTbl(1,0)
            
            else
                
                xTeikeiBunSel = apstrTeikeiBunTbl(0,request("hidTeikeiBunSel"))
                xTeikeiBunTextarea = request("textareaTeikeiBun")
            
            end if
 
           '定型文格納配列に"自由入力"追加
           apstrTeikeiBunTbl(0,apintTeikeiBunCnt) = "自由入力"      
%>

		<tr>
			<td WIDTH="16%" align="center" class="tdHead" colspan="1">
				<font color="white">定型分</font>
			</td>
			<td colspan="1">
				<select name="selTeikeiBun" style="width:350px" onchange="afGetTeikeiBun();">

					<% for xIdx=0 to apintTeikeiBunCnt-1 %>
					<option value="<%= apstrTeikeiBunTbl(0,xIdx) %>"
					<% if Cstr(xIdx) = Cstr(request("hidTeikeiBunSel")) then %>
                     selected
					<% end if %>
					>定型文:<%= apstrTeikeiBunTbl(0,xIdx) %></option>
					<% next %>
					<option value="FREESELECT"
					<% if Cstr(apintTeikeiBunCnt) = Cstr(request("hidTeikeiBunSel")) then %>
                     selected
					<% end if %>					
					>自由入力</option>
				</select>
			</td>
		</tr>
<!--定型分(自由)-->				
		<tr>		
		    <td nowrap WIDTH=100% rowspan="2"colspan="4">	
		    <TEXTAREA rows=4 cols=125 id="textareaTeikeiBun" name="textareaTeikeiBun"><%= xTeikeiBunTextarea %></TEXTAREA> 
		    </td>
        </tr>
     </table>

     <br>
     <%if apintMailAddrCnt > 0 then%>
	<table WIDTH="500px" bgcolor="white"  BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="black">     
 		<tr>
			<td WIDTH="144px" align="center" class="tdHead" colspan="1">
				<font color="white">業者名称</font>
			</td>  
			<td align="center" class="tdHead" colspan="1">
				<font color="white">メールアドレス</font>
			</td> 
		</tr>
		<% for xIdx=0 to apintMailAddrCnt-1 %>
		<tr bgcolor="white" height"25px"> 
			<td><%= apstrMailAddrTbl(1,xIdx)%></td>
			<td>
				<input type="text" name="txtMailAddr<%= apstrMailAddrTbl(0,xIdx)%>" value="<%= apstrMailAddrTbl(2,xIdx)%>" style="width=100%" maxlength=100>
			</td>
		</tr>
		<input type="hidden" name="hidGyosyaCd_Addr" value="<%= apstrMailAddrTbl(0,xIdx)%>">
		<% next %>
     </table>
     
     <% end if %>
     <br>
     
     <table WIDTH="900px" align="center" border="0" cellspacing="0" cellpadding="0">
	    <tr>
		    <td width="100%" height="30px" valign="top" align="center">
			    <input type="button" value="メール送信" id="btnMailSend" name="btnMailSend"  
			    style="width:150px;height:23px;background-color:tomato;color:white;" 
			    onclick="afSubmit(1);">
		    </td>
	    </tr>
     </table>

     <input type="hidden" name="hidUpdFlg">
     <input type="hidden" name="hidAddFlg">
     <input type="hidden" name="hidNewFlg">
	 <input type="hidden" name="hidGyoushaName">
	 <input type="hidden" name="hidShokuzaiName">
	 <input type="hidden" name="hidGyoushaCd">
	 <input type="hidden" name="hidShokuzaiCd">
	 <input type="hidden" name="hidDelNum">
     <input type="hidden" name="hidTeikeiBunSel">
     <input type="hidden" name="hidBlankFlg" value="0">
	 <% for xIdx=0 to apintTeikeiBunCnt-1 %>
     <input type="hidden" name="hidTeikeiBunTextarea" value="<%= apstrTeikeiBunTbl(1,xIdx)  %>">
     <% next %>

     </form>		

	</body>
</html>
	
<%'JAVA SCRIPT%>

<script language="javascript">
<!--
<%
call csFuncChkLength
call csFuncChkSQL
call csFuncIsBlank 
%>

//選択定型文によりテキストエリアに値を設定
function afGetTeikeiBun()
{
var selTeikeiBunNo
var TeikeiBunTextarea
var selTeikeiBunVl

    selTeikeiBunNo=frmPopMail.selTeikeiBun.selectedIndex;
    selTeikeiBunVl=frmPopMail.selTeikeiBun.value;
    if (selTeikeiBunVl == "FREESELECT") {        
        frmPopMail.textareaTeikeiBun.value = "";
    } else {       
        hidTeikeiBunTextarea = "hidTeikeiBunTextarea" + selTeikeiBunNo;
        frmPopMail.textareaTeikeiBun.value = frmPopMail.hidTeikeiBunTextarea[selTeikeiBunNo].value;
    }
}


//サブミット
function afSubmit(UFlg,DelNum)
{
    if (UFlg==1){
        if(afjNyuryokuChk()==false){return false};	            
	    frmPopMail.hidUpdFlg.value=1;
	} else {
        frmPopMail.hidUpdFlg.value=0;	
	    frmPopMail.hidDelNum.value=DelNum;
	    frmPopMail.hidAddFlg.value=0;
	    frmPopMail.hidTeikeiBunSel.value=frmPopMail.selTeikeiBun.selectedIndex;
	}
	
	frmPopMail.submit();
}

//更新前の入力チェック
function afjNyuryokuChk(){

    //定型文テキストエリア
    csFuncChkSQL(frmPopMail.textareaTeikeiBun);
    if (csFuncChkLength(frmPopMail.textareaTeikeiBun,2500)==false){return false};

		<% for xIdx=0 to apintMailAddrCnt-1 %>
			csFuncChkSQL(frmPopMail.txtMailAddr<%= apstrMailAddrTbl(0,xIdx)%>);
			if (csFuncIsBlank(frmPopMail.txtMailAddr<%= apstrMailAddrTbl(0,xIdx)%>,"ﾒｰﾙｱﾄﾞﾚｽ")==false){return false};
			if (csFuncChkLength(frmPopMail.txtMailAddr<%= apstrMailAddrTbl(0,xIdx)%>,100)==false){return false};
		<% next %>
	
	return true;
}

//-->
</script>

<%	
end sub
%>

<%
function afInsMailFile()
'************************************************************************
'*  関数名　　: function afInsMailFile() 
'*  版数　　　: 001
'*  機能概要　: L_メールFにデータ登録
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Ver 8.12.4  新規作成 by 山村
'*          　: 2009/11/09 Ver 9.11.09 送信ﾒｰﾙ内容の修正 by 鈴木
'************************************************************************
Dim xSql
Dim xDenpyoNo
Dim xIdx
Dim xJdx
Dim xKdx
Dim ArrMaildata(10)
Dim apintMaildataCnt
Dim apstrMaildataTbl()
Dim Flg_Send

on error resume next

afInsMailFile = false

    '送信フラグ設定
    if request("hidKbn") = "" then
        'アスピット用
        Flg_Send = 0
    else 
        'TOHO用
        Flg_Send = 1
    end if

    '固定挿入データを配列に設定(0～10)
    ArrMaildata(0)="～食の安心情報登録依頼～"
    ArrMaildata(1)="企業様より食の安心情報登録のご依頼がありました。"
    ArrMaildata(2)=""
    ArrMaildata(3)="＜依頼企業＞"
    ArrMaildata(4)=Session("wk_ComName")
    ArrMaildata(5)=""
    ArrMaildata(6)="＜メッセージ＞"
    ArrMaildata(7)=request("textareaTeikeiBun")
    ArrMaildata(8)=""
    ArrMaildata(9)="＜対象食材＞"
    ArrMaildata(10)="業者食材CD / 業者食材名称"

    'FD_メール送信リスト取得		
    xSql = "SELECT 業者CD,業者食材CD,業者食材名称,送信先ﾒｰﾙｱﾄﾞﾚｽ FROM FD_メール送信リスト "
	xSql = xSql & "where 企業CD = '" & apintKigyoCd & "'"
	xSql = xSql & "  AND ユーザID = '" & apintLogonIDCd & "'"
	xSql = xSql & "  AND 送信フラグ = '0'"
	xSql = xSql & "  ORDER BY 業者CD,業者食材CD"
	
	select case cfMkArraySearchData(xSql,apintMaildataCnt,apstrMaildataTbl,false)
		case SQL_DATA_NONE
	'データ無し処理
		call asMsgHTML("検索対象データがありませんでした")
		exit function
			
	case SQL_NG
	'エラー
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
	    call csOutputLogTxt(err.number, "afInsMailFile(popmail.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		exit function
	end select
	
    for xIdx=0 to apintMaildataCnt-1
        '行番号0～10Insert
        for xJdx=0 to 10
 			xSql = "INSERT INTO L_メールF ("
			xSql = xSql & "ProgramID,ﾒｰﾙｱﾄﾞﾚｽ,行番号,企業名,メッセージ,送信者フラグ "
			xSql = xSql & ") ("
			xSql = xSql & "SELECT 'FMF050', '" & apstrMaildataTbl(3,xIdx) & "','" & xJdx & "',仕入先略称, "
			xSql = xSql & "'" & ArrMaildata(xJdx) & "',"
			xSql = xSql & "'" & Flg_Send & "'"
			xSql = xSql & " FROM M_仕入先 WHERE 仕入先CD =" & apstrMaildataTbl(0,xIdx)  & ")"

			objConn.EXECUTE xSql
   
			if err <> 0 then
			'エラー
			    objConn.RollbackTrans  
		        call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
			    call csOutputLogTxt(err.number, "afInsMailFile(n_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
				exit function
			end if
        next
			            
       '行番号11～Insert
       xKdx = 11
           
       '現業者CD次業者CDが変わるまでループ処理
        Do while 1
            '現業者CDと次業者CDが違ったらまたは業者CDが最終行だったら行番号に99999を設定
            if apintMaildataCnt-1 <> xIdx then
		        if Cstr(apstrMaildataTbl(0,xIdx)) <> Cstr(apstrMaildataTbl(0,xIdx+1)) then
			        xKdx=99999
			    end if
		    else
		        xKdx=99999
		    end if
		    xSql = "INSERT INTO L_メールF ("
		    xSql = xSql & "ProgramID,ﾒｰﾙｱﾄﾞﾚｽ,行番号,企業名,メッセージ,送信者フラグ "
		    xSql = xSql & ") ("
		    xSql = xSql & "SELECT 'FMF050', '" & apstrMaildataTbl(3,xIdx) & "','" & xKdx & "',仕入先略称, "
		    xSql = xSql & "'" & apstrMaildataTbl(1,xIdx) & "/" & apstrMaildataTbl(2,xIdx) & "',"
		    xSql = xSql & "'" & Flg_Send & "'"
		    xSql = xSql & " FROM M_仕入先 WHERE 仕入先CD =" & apstrMaildataTbl(0,xIdx)  & ")"

		    objConn.EXECUTE xSql
           
		    if err <> 0 then
		    'エラー
		        objConn.RollbackTrans  
			    call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
			    call csOutputLogTxt(err.number, "afInsMailFile(popmail.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			    exit function
		    end if
			    
            'ループ判定処理
		    '最終行でなく、現業者CDと次業者コードが違ったらループ終了
		    if apintMaildataCnt-1 <> xIdx then
		        if Cstr(apstrMaildataTbl(0,xIdx)) <> Cstr(apstrMaildataTbl(0,xIdx+1)) then
			        Exit Do
			    else
			        '同じならカウントアップ 
			        xIdx=xIdx+1
			        xKdx=xKdx+1
			    end if
		    else
		        '最終行ならループ終了
		        Exit Do
		    end if
        Loop 
    next
			    
afInsMailFile = true

end function
%>

<%
function afInsMailSend()
'************************************************************************
'*  関数名　　: function afInsMailSend() 
'*  版数　　　: 001
'*  機能概要　: FD_メール送信リストにデータ登録
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/11 Ver 8.12.11 新規作成 by 山村
'*          　: 2009/05/20 Ver 9.5.18 食材新規登録に対応 by 鈴木
'*  　　　　　: 2010/09/09 Ver 10.9.9 新規フラグ設定値変更 by 樋野
'************************************************************************
Dim xSql                 'SQL文
Dim apintInsMailSendCnt  'データ格納テーブル
Dim apintInsMailSendTbl()'データ格納テーブル
Dim xIdx

afInsMailSend = false
    
    '新規登録ではない場合、FD_メール送信リスト存在有無確認		
    If CStr(request("hidNewFlg")) <> "1" Then
		'SQL作成
		xSql = "SELECT 企業CD FROM FD_メール送信リスト "
		xSql = xSql & "where 企業CD=" & apintKigyoCd 
		xSql = xSql & "  AND 業者CD=" & request("hidGyoushaCd") 
		xSql = xSql & "  AND 業者食材CD='" & request("hidShokuzaiCd") & "'"
		xSql = xSql & "  AND ユーザID = '" & apintLogonIDCd & "'"	
		xSql = xSql & "  AND 送信フラグ=0"
		'SQL実行
		select case cfMkArraySearchData(xSql,apintInsMailSendCnt,apintInsMailSendTbl,false)			
		case SQL_NG
		    'エラー
		    call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		    call csOutputLogTxt(err.number, "afInsMailSend(popmail.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			exit function	
		end select
		
		'既にデータが存在する場合はInsert処理を行わない
		if apintInsMailSendCnt > 0 then
		    afInsMailSend = true
			exit function
		end if
		
	End If
	
	
	xSql = ""
	xSql = xSql & "INSERT INTO"
	xSql = xSql & "       FD_メール送信リスト "
	xSql = xSql & "     ( 企業CD"
	xSql = xSql & "     , 業者CD"
	xSql = xSql & "     , 業者名称"
	xSql = xSql & "     , 業者食材CD"
	xSql = xSql & "     , 業者食材名称"
	xSql = xSql & "     , 送信フラグ"
	xSql = xSql & "     , 新規フラグ"
	xSql = xSql & "     , ユーザID"
	xSql = xSql & "     , 更新日付"
	xSql = xSql & ") VALUES ("
	xSql = xSql & "        " & apintKigyoCd
	xSql = xSql & "     ,  " & request("hidGyoushaCd")
	xSql = xSql & "     , '" & request("hidGyoushaName") & "'"
	xSql = xSql & "     , '" & request("hidShokuzaiCd") & "'"
	xSql = xSql & "     , '" & request("hidShokuzaiName") & "'"
	xSql = xSql & "     , '0'"
	xSql = xSql & "     ,  " & apintNewFlg
	xSql = xSql & "     ,  '" & Session("LogonID") & "'"
	xSql = xSql & "     , '" & cfSetDatetime() & "'"
	xSql = xSql & ")"
	objConn.EXECUTE xSql
   
	if err <> 0 then
	    'エラー
	    'ﾛｰﾙﾊﾞｯｸ
	    objConn.RollbackTrans  
	    call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afInsMailSend(popmail.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		exit function
	end if	

afInsMailSend = true

end function

%>
<%
function afUpdMailAddress()
'************************************************************************
'*  関数名　　: function afUpdMailAddress() 
'*  版数　　　: 001
'*  機能概要　: ﾒｰﾙｱﾄﾞﾚｽ更新
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/11 Ver 8.12.11 新規作成 by 山村
'************************************************************************
Dim xSql               'SQL文
Dim xIdx               '添字
Dim xGyosyaCd

afUpdMailAddress = false
        
	'メールアドレスのUPDATE	
	xGyosyaCd= split(request("hidGyosyaCd_Addr"), ", ")
	
	for xIdx= 0 to ubound(xGyosyaCd)
		xSql = "UPDATE FD_メール送信リスト SET "
		xSql = xSql & " 送信先ﾒｰﾙｱﾄﾞﾚｽ='" & request("txtMailAddr" & xGyosyaCd(xIdx))  & "' " 
		xSql = xSql & "where 企業CD=" & apintKigyoCd 
		xSql = xSql & "  AND 業者CD=" & xGyosyaCd(xIdx)
		xSql = xSql & "  AND ユーザID = '" & apintLogonIDCd & "'"		
		xSql = xSql & "  AND 送信フラグ=0"		

		objConn.EXECUTE xSql
   
		if err <> 0 then
		    'エラー
		    'ﾛｰﾙﾊﾞｯｸ
		    objConn.RollbackTrans  
		    call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
			call csOutputLogTxt(err.number, "afUpdMailAddress(popmail.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
			exit function
		end if
	
	next	

afUpdMailAddress = true

end function
%>

<%
function afUpdMailSend()
'************************************************************************
'*  関数名　　: function afUpdMailSend() 
'*  版数　　　: 001
'*  機能概要　: FD_メール送信リスト更新
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/11 Ver 8.12.11 新規作成 by 山村
'************************************************************************
Dim xSql               'SQL文
Dim xIdx               '添字

afUpdMailSend = false
        
	xSql = "UPDATE FD_メール送信リスト SET "
	xSql = xSql & " 送信フラグ = '1', "
	xSql = xSql & " 送信日時='" & cfSetDatetime() & "',"
	xSql = xSql & " 更新日付='" & cfSetDatetime() & "'"
	xSql = xSql & " WHERE 企業CD = " & apintKigyoCd
	xSql = xSql & " AND ユーザID = '" & apintLogonIDCd & "'"
	xSql = xSql & " AND 送信フラグ =0 "
		    	
	objConn.execute xSql
			
	if err <> 0 then
	    'ﾛｰﾙﾊﾞｯｸ
	    objConn.RollbackTrans  
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afUpdMailSend(popmail.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		exit function
	end if		

afUpdMailSend = true

end function
%>


<%
function afDelMailSend(afDelNum)
'************************************************************************
'*  関数名　　: function afDelMailSend() 
'*  版数　　　: 001
'*  機能概要　: FD_メール送信リストからデータ削除
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/11 Ver 8.12.11 新規作成 by 山村
'************************************************************************
Dim xSql
Dim xGyoushaCd
Dim xShokuzaiCd
Dim xKeyCd

afDelMailSend = false

    xGyoushaCd = "hidGyoushaCd" + afDelNum
    xShokuzaiCd = "hidShokuzaiCd" + afDelNum
    xKeyCd = "hidKeyCd" + afDelNum

	xSql = "DELETE FROM FD_メール送信リスト "
	xSql = xSql & "WHERE 企業CD = " & apintKigyoCd
	xSql = xSql & "  AND 業者CD = " & request(xGyoushaCd)
	xSql = xSql & "  AND 業者食材CD = '" & request(xShokuzaiCd) & "'"
	xSql = xSql & "  AND KeyCD = " & request(xKeyCd)
	xSql = xSql & "  AND ユーザID = '" & apintLogonIDCd & "'"
	xSql = xSql & "  AND 送信フラグ = '0'"
	
	objConn.EXECUTE xSql
       
	if err <> 0 then
	'エラー
	    objConn.RollbackTrans  
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afDelMailSend(popmail.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf050")
		exit function
	end if
	
afDelMailSend = true

end function
%>

<%
Sub asMsgHTML(apErrMsg)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/11 Ver 8.12.11 新規作成 by 山村
'************************************************************************

	'HTML作成
%>
	<!-- <body onload="parent.fraList.frmListCommand.submit();"> -->

	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="80%" width="100%">
	    <tr align="center">
		    <td NOWRAP align="center"><font color="red"><strong><%=apErrMsg%><strong></font></td>
	    </tr>
	</table>
	</center>
 	<form action="popmail.asp" method="post" name="frmPopMail" target="fraPopMail">
        <input type="hidden" name="hidUpdFlg">
        <input type="hidden" name="hidAddFlg">
        <input type="hidden" name="hidNewFlg">
        <input type="hidden" name="hidBlankFlg" value="1">
	    <input type="hidden" name="hidGyoushaName">
	    <input type="hidden" name="hidShokuzaiName">
	    <input type="hidden" name="hidGyoushaCd">
	    <input type="hidden" name="hidShokuzaiCd">
	    <input type="hidden" name="hidDelNum">
        <input type="hidden" name="hidTeikeiBunSel">
    </form>
	</body>
	</html>

<%
end sub
%>

<%
Sub asMailSendEndHTML()
'************************************************************************
'*  関数名　　: Sub asMailSendEndHTML() 
'*  版数　　　: 001
'*  機能概要　: 送信完了時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/11 Ver 8.12.11 新規作成 by 山村
'************************************************************************

	'HTML作成
%>
	<!-- <body onload="parent.fraList.frmListCommand.submit();"> -->

	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="80%" width="100%">
	    <tr align="center">
		    <td NOWRAP align="center"><font color="red"><strong>メール送信予約が完了しました。<strong></font></td>
	    </tr>
	    <tr align="center">
		    <td NOWRAP align="center"><font color="red">※実際にメールが送信されるまでには、多少時間がかかります。</font></td>
	    </tr>
	</table>
	</center>
 	<form action="popmail.asp" method="post" name="frmPopMail" target="fraPopMail">
        <input type="hidden" name="hidUpdFlg">
        <input type="hidden" name="hidAddFlg">
        <input type="hidden" name="hidNewFlg">
        <input type="hidden" name="hidBlankFlg" value="1">
	    <input type="hidden" name="hidGyoushaName">
	    <input type="hidden" name="hidShokuzaiName">
	    <input type="hidden" name="hidGyoushaCd">
	    <input type="hidden" name="hidShokuzaiCd">
	    <input type="hidden" name="hidDelNum">
        <input type="hidden" name="hidTeikeiBunSel">
    </form>
    
	</body>
	</html>

<%
end sub
%>