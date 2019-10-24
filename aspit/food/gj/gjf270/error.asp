<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名　  : error.asp
'*  機能概要　　　: エラー画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Dim xStrMsg

	'メッセージ作成
	select case CLng(Request("errorCd"))
	case P_CON_MSG_NODATA
		xStrMsg = MSG_INF007
	case P_CON_MSG_KIGYOU_NODATA
		xStrMsg = "企業仕入先マスタの登録がありません"
	case P_CON_MSG_KAMOKU_NODATA
		xStrMsg = "選択企業の科目が取得できませんでした"		
	case P_CON_MSG_KAIKAKESIMEZUMI
		xStrMsg = "選択企業は買掛締済みです<br>" & Request("KaikakeSimeDate") & "以前の納品日の入力は出来ません"
	case P_CON_MSG_KOUSINKANRYOU
		xStrMsg = MSG_INF003
    Case P_CON_MSG_NODATA_FOR_UPDATE
		xStrMsg = "更新対象データがありません"
	case P_CON_MSG_DATABASE
		xStrMsg = MSG_ERR001
	end select
%>
<html>
    <%Call asCreateHtml_Head %>
    <body>
	    <table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	        <tr align="center">
                <td NOWRAP align="center">
	                <center>
	                    <font color="red" ><strong><%=xStrMsg%><br></strong></font>
                        <%If Request("menuFlag") = "1" Then%>
			                <!--ﾒﾆｭｰ画面に戻る-->
			                <form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
				                <input type="submit" value="ﾒﾆｭｰに戻る" style="height:25px; width:100px;">
			                </form>
                        <%End If%>
	                </center>
                </td>
            </tr>
	    </table>
    </body>
</html>
