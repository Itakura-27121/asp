<%@ Language=VBScript %>
<% Option Explicit %>
<%	
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 大分類マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　    : 2001/02/02 Ver 001 版数を001とする  by 山本
'*				  : 2012/08/27 Rev 12.8.27 集計分類登録機能追加　by 酒匂
'*          　　　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'*          　　　: Rev 24.5.16 V2A9-846 大分類削除における食材マスタの内部エラー解消について（s-1260） by メーダーヴィ
'************************************************************************

'**********************************************************************
'*                         インクルード
'**********************************************************************　　
%>	
<!--#include File="../../common/include.asp"-->	
<HTML>
<!-- Revision 17.9.5 -->
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>食材大分類マスタ</title>
</HEAD>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GMF170"	'Insert 2001/03/16(Fri) By Yamaguchi.

    call asMain()

sub asMain()
    
    call cfSessionSet()
    
    if not cfSessionChk()=true then exit sub
%>	
		<frameset cols="252px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
			<frameset rows="*,50px" frameborder="YES" border="1" framespacing="1" cols="*">
		        <frame name="fraList" scrolling="AUTO" SRC="" marginheight="5px" marginwidth="5px">
		        </frame>
		        <frame name="fraCommand" scrolling="NO" SRC="" marginheight="5px" marginwidth="5px">
		        </frame>
		    </frameset>
		    <frameset rows="60px,*" frameborder="Yse" border="1" framespacing="1" cols="*" >
		        <frame name="fraTitle" SRC="title.asp" marginheight="5px" marginwidth="5px">
		        </frame>
		        <frame name="fraMeisai" SRC="../null.asp" marginheight="5px" marginwidth="5px">
		        </frame>
		    </frameset>
		</frameset>

	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
	</html>

<%
end sub
%>
