
<!DOCTYPE html>
<html lang="zh-CN">
<head>
<h1>Python最简单的一个接口自动化框架</h1>

  <p>读取一个Excel中的一条数据用例，请求接口，然后返回结果并反填到excel中。过程中会生成请求回来的文本，当然还会生成一个xml文件。具体的excel文件如下：</p>
</blockquote>

<table>
<thead>
<tr>
  <th>ID</th>
  <th>测试要点</th>
  <th>CityName</th>
  <th>CountryName</th>
  <th>期望值</th>
  <th>实际值</th>
  <th>结果</th>
  <th>响应时间</th>
</tr>
</thead>
<tbody><tr>
  <td>1</td>
  <td>北京天气</td>
  <td>beijing</td>
  <td>china</td>
  <td>Beijing</td>
  <td></td>
  <td></td>
  <td></td>
</tr>
<tr>
  <td>2</td>
  <td>上海天气</td>
  <td>shanghai</td>
  <td>china</td>
  <td>Success</td>
  <td></td>
  <td></td>
  <td></td>
</tr>
</tbody></table>


<h1 id="代码方案">代码方案</h1>



<pre class="prettyprint"><code class="language-python hljs "><span class="hljs-comment"># -*- coding: UTF-8 -*- </span>
<span class="hljs-keyword">from</span> xml.dom <span class="hljs-keyword">import</span> minidom
<span class="hljs-keyword">import</span> xlrd
<span class="hljs-keyword">import</span> openpyxl
<span class="hljs-keyword">import</span> requests
<span class="hljs-keyword">import</span> json
<span class="hljs-keyword">import</span> sys
<span class="hljs-keyword">import</span> HTMLParser
<span class="hljs-keyword">import</span> os
<span class="hljs-keyword">import</span> re
<span class="hljs-keyword">import</span> codecs
<span class="hljs-keyword">import</span> time
<span class="hljs-keyword">import</span> datetime

reload(sys)
sys.setdefaultencoding(<span class="hljs-string">'utf-8'</span>)

<span class="hljs-class"><span class="hljs-keyword">class</span> <span class="hljs-title">OptionExcelData</span><span class="hljs-params">(object)</span>:</span>
    <span class="hljs-string">"""对Excel进行操作，包括读取请求参数，和填写操作结果"""</span>
    <span class="hljs-function"><span class="hljs-keyword">def</span> <span class="hljs-title">__init__</span><span class="hljs-params">(self, excelFile,excelPath=<span class="hljs-string">''</span>)</span>:</span>
        self.excelFile = excelFile
        self.excelPath = excelPath
        self.caseList = []

    <span class="hljs-string">"""
    传入：传入用例Excel名称
    返回：[],其中元素为{},每个{}包含行号、城市、国家和期望结果的键值对
    """</span>
    <span class="hljs-function"><span class="hljs-keyword">def</span> <span class="hljs-title">getCaseList</span><span class="hljs-params">(self,excelFile,excelPath=<span class="hljs-string">''</span>)</span>:</span>
        readExcel = xlrd.open_workbook(fileName)                            <span class="hljs-comment">#读取指定的Excel</span>
        <span class="hljs-keyword">try</span>:
            table = readExcel.sheet_by_index(<span class="hljs-number">0</span>)                             <span class="hljs-comment">#获取Excel的第一个sheet</span>
            trows = table.nrows                                             <span class="hljs-comment">#获取Excel的行数</span>
            <span class="hljs-keyword">for</span> n <span class="hljs-keyword">in</span> range(<span class="hljs-number">1</span>,trows):
                tmpdict = {}                                                <span class="hljs-comment">#把一行记录写进一个{}</span>
                tmpdict[<span class="hljs-string">'id'</span>] = n                                           <span class="hljs-comment">#n是Excel中的第n行</span>
                tmpdict[<span class="hljs-string">'CityName'</span>] = table.cell(n,<span class="hljs-number">2</span>).value
                tmpdict[<span class="hljs-string">'CountryName'</span>] = table.cell(n,<span class="hljs-number">3</span>).value
                tmpdict[<span class="hljs-string">'Rspect'</span>] = table.cell(n,<span class="hljs-number">4</span>).value
                self.caseList.append(tmpdict)
        <span class="hljs-keyword">except</span> Exception, e:
            <span class="hljs-keyword">raise</span>
        <span class="hljs-keyword">finally</span>:
            <span class="hljs-keyword">pass</span>
        <span class="hljs-keyword">return</span> self.caseList

    <span class="hljs-string">"""
    传入：请求指定字段结果，是否通过，响应时间
    返回：
    """</span>
    <span class="hljs-function"><span class="hljs-keyword">def</span> <span class="hljs-title">writeCaseResult</span><span class="hljs-params">(self,resultBody,isSuccess,respTime,\
        excelFile,theRow,theCol=<span class="hljs-number">5</span>)</span>:</span>
        writeExcel = openpyxl.load_workbook(excelFile)                      <span class="hljs-comment">#加载Excel，后续写操作</span>
        <span class="hljs-keyword">try</span>:
            wtable = writeExcel.get_sheet_by_name(<span class="hljs-string">'Sheet1'</span>)                 <span class="hljs-comment">#获取名为Sheet1的sheet</span>
            wtable.cell(row=theRow+<span class="hljs-number">1</span>,column=theCol+<span class="hljs-number">1</span>).value = resultBody    <span class="hljs-comment">#填写实际值</span>
            wtable.cell(row=theRow+<span class="hljs-number">1</span>,column=theCol+<span class="hljs-number">2</span>).value = isSuccess     <span class="hljs-comment">#填写是否通过</span>
            wtable.cell(row=theRow+<span class="hljs-number">1</span>,column=theCol+<span class="hljs-number">3</span>).value = respTime      <span class="hljs-comment">#填写响应时间</span>
            writeExcel.save(excelFile)
        <span class="hljs-keyword">except</span> Exception, e:
            <span class="hljs-keyword">raise</span>
        <span class="hljs-keyword">finally</span>:
            <span class="hljs-keyword">pass</span>


<span class="hljs-class"><span class="hljs-keyword">class</span> <span class="hljs-title">GetWeather</span><span class="hljs-params">(object)</span>:</span>
    <span class="hljs-string">"""获取天气的http请求"""</span>
    <span class="hljs-function"><span class="hljs-keyword">def</span> <span class="hljs-title">__init__</span><span class="hljs-params">(self, serviceUrl,requestBody,headers)</span>:</span>
        self.serviceUrl = serviceUrl
        self.requestBody = requestBody
        self.headers = headers
        self.requestResult = {}

    <span class="hljs-string">"""
    传入：请求地址，请求体，请求头
    返回：返回{}，包含响应时间和请求结果的键值对
    """</span>
    <span class="hljs-function"><span class="hljs-keyword">def</span> <span class="hljs-title">getWeath</span><span class="hljs-params">(self,serviceUrl,requestBody,headers)</span>:</span>
        timebefore = time.time()                                            <span class="hljs-comment">#获取请求开始的时间，不太严禁</span>
        tmp = requests.post(serviceUrl,data=requestBody,\
            headers=headers)
        timeend = time.time()                                               <span class="hljs-comment">#获取请求结束的时间</span>
        tmptext = tmp.text
        self.requestResult[<span class="hljs-string">'text'</span>] = tmptext                                <span class="hljs-comment">#记录响应回来的内容</span>
        self.requestResult[<span class="hljs-string">'time'</span>] = round(timeend - timebefore,<span class="hljs-number">2</span>)          <span class="hljs-comment">#计算响应时间</span>
        <span class="hljs-keyword">return</span> self.requestResult

<span class="hljs-class"><span class="hljs-keyword">class</span> <span class="hljs-title">XmlReader</span>:</span>
    <span class="hljs-string">"""操作XML文件"""</span>
    <span class="hljs-function"><span class="hljs-keyword">def</span> <span class="hljs-title">__init__</span><span class="hljs-params">(self,testFile,testFilePath=<span class="hljs-string">''</span>)</span>:</span>
        self.fromXml = testFile
        self.xmlFilePath = testFilePath
        self.resultList = []

    <span class="hljs-function"><span class="hljs-keyword">def</span> <span class="hljs-title">writeXmlData</span><span class="hljs-params">(self,resultBody,testFile,testFilePath=<span class="hljs-string">''</span>)</span>:</span>
        tmpXmlFile = codecs.open(testFile,<span class="hljs-string">'w'</span>,<span class="hljs-string">'utf-16'</span>)                     <span class="hljs-comment">#新建xml文件</span>
        tmpLogFile = codecs.open(testFile+<span class="hljs-string">'.log'</span>,<span class="hljs-string">'w'</span>,<span class="hljs-string">'utf-16'</span>)              <span class="hljs-comment">#新建log文件</span>

        tmp1 = re.compile(<span class="hljs-string">r'\&lt;.*?\&gt;'</span>)                                     <span class="hljs-comment">#生成正则表达式:&lt;*?&gt;</span>
        tmp2 = tmp1.sub(<span class="hljs-string">''</span>,resultBody[<span class="hljs-string">'text'</span>])                              <span class="hljs-comment">#替换相应结果中的&lt;*?&gt;</span>
        html_parser = HTMLParser.HTMLParser()
        xmlText = html_parser.unescape(tmp2)                                <span class="hljs-comment">#转换html编码</span>

        <span class="hljs-keyword">try</span>:
            tmpXmlFile.writelines(xmlText.strip())                          <span class="hljs-comment">#去除空行并写入xml</span>
            tmpLogFile.writelines(<span class="hljs-string">'time: '</span>+\
                str(resultBody[<span class="hljs-string">'time'</span>])+<span class="hljs-string">'\r\n'</span>)                             <span class="hljs-comment">#把响应时间写入log</span>
            tmpLogFile.writelines(<span class="hljs-string">'text: '</span>+resultBody[<span class="hljs-string">'text'</span>].strip())      <span class="hljs-comment">#把请求回来的文本写入log</span>
        <span class="hljs-keyword">except</span> Exception, e:
            <span class="hljs-keyword">raise</span>
        <span class="hljs-keyword">finally</span>:
            tmpXmlFile.close()
            tmpLogFile.close()

    <span class="hljs-string">"""返回一个list"""</span>
    <span class="hljs-function"><span class="hljs-keyword">def</span> <span class="hljs-title">readXmlData</span><span class="hljs-params">(self,testFile,testFilePath=<span class="hljs-string">''</span>)</span>:</span>
        tmpXmlFile = minidom.parse(testFile)
        root = tmpXmlFile.documentElement
        tmpValue = root.getElementsByTagName(<span class="hljs-string">'Status'</span>)[<span class="hljs-number">0</span>].\
        childNodes[<span class="hljs-number">0</span>].data
        <span class="hljs-keyword">return</span> tmpValue                                                     <span class="hljs-comment">#获取特定字段并返回结果，此处选取Status</span>


<span class="hljs-keyword">if</span> __name__ == <span class="hljs-string">'__main__'</span>:

    requesturl = <span class="hljs-string">'http://www.webservicex.net/globalweather.asmx/GetWeather'</span>
    requestHeadrs = {<span class="hljs-string">"Content-Type"</span>:<span class="hljs-string">"application/x-www-form-urlencoded"</span>}
    fileName = <span class="hljs-string">u'用例内容.xlsx'</span>

    ed = OptionExcelData(fileName)  
    testCaseList = ed.getCaseList(ed.excelFile)

    <span class="hljs-keyword">for</span> caseDict <span class="hljs-keyword">in</span> testCaseList:
        caseId = caseDict[<span class="hljs-string">'id'</span>]
        cityName = caseDict[<span class="hljs-string">'CityName'</span>]
        countryName = caseDict[<span class="hljs-string">'CountryName'</span>]
        rspect = caseDict[<span class="hljs-string">'Rspect'</span>]
        requestBody = <span class="hljs-string">'CityName='</span>+cityName+<span class="hljs-string">'&amp;CountryName='</span>+countryName

        getWeather = GetWeather(requesturl,requestBody,requestHeadrs)
        <span class="hljs-comment">#获取请求结果</span>
        tmpString = getWeather.getWeath(getWeather.serviceUrl,\
            getWeather.requestBody,getWeather.headers)

        xd = XmlReader(str(caseId) + <span class="hljs-string">'.xml'</span>)
        <span class="hljs-comment">#把请求内容写入xml和log</span>
        xd.writeXmlData(tmpString,xd.fromXml)
        response = xd.readXmlData(str(caseId) + <span class="hljs-string">'.xml'</span>)
        respTime = tmpString[<span class="hljs-string">'time'</span>]
        <span class="hljs-keyword">if</span> response == rspect:
            theResult = <span class="hljs-string">'Pass'</span>
        <span class="hljs-keyword">else</span>:
            theResult = <span class="hljs-string">'False'</span>
      ed.writeCaseResult(response,theResult,respTime,fileName,caseId)</code></pre>            </div>
						<link href="https://csdnimg.cn/release/phoenix/mdeditor/markdown_views-7b4cdcb592.css" rel="stylesheet">
                </div>
	</article>
</div>
  <div class="hide-article-box hide-article-pos text-center">
    <div class="border"></div>
        <a class="btn article-footer-btn" id="btn-readmore" data-track-view='{"mod":"popu_376","con":",https://blog.csdn.net/cakushin7433/article/details/52929042,"}' data-track-click='{"mod":"popu_376","con":",https://blog.csdn.net/cakushin7433/article/details/52929042,"}'>阅读更多</a>
        <a class="btn article-footer-btn article-footer-bookmark-btn" >
      <svg class="icon no-active hover-hide" aria-hidden="true">
        <use xlink:href="#csdnc-bookmark"></use>
      </svg>
      <span>收藏</span>
</html>
