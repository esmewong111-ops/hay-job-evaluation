// Run with Node.js and @oai/artifact-tool available. The prebuilt workbook needs neither.
import {Workbook, SpreadsheetFile} from '@oai/artifact-tool'
import assert from 'node:assert/strict'
const w=Workbook.create()
function sheet(name,rows,widths,headers){
 const s=w.worksheets.add(name),n=widths.length,all=s.getRangeByIndexes(0,0,rows.length,n)
 all.values=rows.map(r=>[...r,...Array(n-r.length).fill(null)])
 all.format={font:{name:'Microsoft YaHei',size:10,color:'#17344A'},verticalAlignment:'center',wrapText:true,rowHeight:44}
 widths.forEach((v,i)=>s.getRangeByIndexes(0,i,rows.length,1).format.columnWidth=v)
 rows.forEach((r,i)=>{
 let b=s.getRangeByIndexes(i,0,1,n)
 if(r.length===1)b.merge()
 if(headers.includes(i)){b.format.fill=i?'#126A70':'#15364E';b.format.font={bold:true,color:'#FFFFFF',size:i?10:14};b.format.rowHeight=31}
 else b.format.fill=i%2?'#EDF5F6':'#F7FAFC'
 })
 s.showGridLines=false;s.freezePanes.freezeRows(2);return s
}
const opts=['上山型 平路型 下山型','基本 初等业务 中等业务 高等业务 基本专门技术 熟练专门技术 精通专门技术 权威专门技术','起码 相关 多样 广博 全面','基本 重要 关键','高度常规性 常规性 半常规性 标准化 明确规定 广泛规定 一般规定 抽象规定','重复性 模式化 中间型 适应性 无先例','有规定 受控制 标准化 一般性规范 有指导 方向性指导 广泛性指引 战略性指引 一般性无指引','后勤 辅助 分摊 主要','微小 少量 中级 大量'].map(x=>x.split(' '))
const kh=[
[57,66,76,76,87,100,100,115,132,132,152,175,175,200,230],
[76,87,100,100,115,132,132,152,175,175,200,230,230,264,304],
[100,115,132,132,152,175,175,200,230,230,264,304,304,350,400],
[132,152,175,175,200,230,230,264,304,304,350,400,400,460,528],
[175,200,230,230,264,304,304,350,400,400,460,528,528,608,700],
[230,264,304,304,350,400,400,460,528,528,608,700,700,800,920],
[304,350,400,400,460,528,528,608,700,700,800,920,920,1056,1216],
[400,460,528,528,608,700,700,800,920,920,1056,1216,1216,1400,1600]]
const ps=[[10,14,19,22,33],[12,16,22,29,38],[14,19,25,33,43],[16,22,29,38,50],[19,25,33,43,57],[22,29,38,50,66],[25,33,43,57,76],[29,38,50,66,87]].map(r=>r.map(x=>x/100))
const ac=[
[12,16,22,29,16,22,29,38,22,29,38,50,29,38,50,66],
[19,25,33,43,25,33,43,57,33,43,57,76,43,57,76,100],
[29,38,50,66,38,50,66,87,50,66,87,115,66,87,115,152],
[43,57,76,100,57,76,100,132,76,100,132,175,100,132,175,230],
[66,87,115,152,87,115,152,200,115,152,200,264,152,200,264,350],
[100,132,175,230,132,175,230,304,175,230,304,400,230,304,400,528],
[152,200,264,350,200,264,350,460,264,350,460,608,350,460,608,800],
[230,304,400,528,304,400,528,700,400,528,700,920,528,700,920,1216],
[350,460,608,800,460,608,800,1056,608,800,1056,1400,800,1056,1400,1840]]
const labels=['部门','岗位名称','价值量','岗位类型','专业理论知识','管理诀窍','人际技能','思维环境','思维难度','行动自由度','结果影响','责任规模','智能水平','解决问题','职务责任','第一权重','第二权重','原评分','分差','定档备注']
const widths=[15,23,12,11,17,11,11,14,11,16,11,11,11,11,11,11,11,12,12,32]
const main=sheet('下拉评估',[['海氏岗位价值评估    /    下拉模板'],['蓝字可修改。A 列填部门，B 列填岗位，D 至 L 列下拉选档，C 列自动出分。第 5 至 54 行可填 50 个岗位。'],[],labels,...Array.from({length:50},()=>[])],widths,[0,2,3])
const orig=sheet('原评分',[['原评分存档    /    将评估页 A 至 O 列复制到此页第 3 行起，仅粘贴值'],labels.slice(0,15),...Array.from({length:50},()=>[])],widths.slice(0,15),[0,1])
orig.getRange('C3:C52').setNumberFormat('0.00');orig.getRange('N3:N52').setNumberFormat('0%')
const guide=sheet('选档说明',[
['使用方法    /    先按实际权责选档，再对照原评分'],
['项目','判断要点','操作与示例'],
['新增及修改','首张表A列填部门，B列填岗位，D至L列选档，T列可记录理由。','选中单元格后点右侧箭头。请仅粘贴值，保留下拉设置。'],
['对照与恢复','首次定档后把评估页 A5:O54 复制到原评分 A3，仅粘贴值。按部门和岗位匹配，未存档或重复时分差留空。','从原评分页复制对应行的D到L列，在首张表选择性粘贴为值。'],
['计算规则','价值量 = 智能水平 ×（1＋解决问题能力）× 第一权重 ＋ 职务责任 × 第二权重。','显示两位小数，计算保留精度。选项不全时暂不出分。'],
['上山型','主动争取客户、订单或经营机会。','第一权重 40%    第二权重 60%'],
['平路型','按稳定流程和交付标准执行或支持。','第一权重 50%    第二权重 50%'],
['下山型','独立上岗需要较高的专业技术门槛。','第一权重 70%    第二权重 30%'],
['因素','如何判断','定档参考'],
['专业理论知识','考虑独立完成核心任务所需的知识与技术。','普通文职常用中等业务，技术应用可评高等业务，主管可参照基本专门技术。'],
['管理诀窍','看是否要协调、整合工作及承担决策。','执行为起码，影响协作为相关，部门负责人可参照多样。'],
['人际技能','看沟通是否直接决定成果。','传递信息为基本，督导为重要，以说服谈判为核心可选关键。'],
['思维环境','看规程、先例和上级帮助有多具体。','标准化有流程可循，明确规定允许自主选择办法，广泛规定侧重目标。'],
['思维难度','看要套用模式、组合方法还是创造新方案。','普通异常可选中间型，需调整现有方法解决新问题可选适应性。'],
['行动自由度','看决策前是否需报批、遇到例外能否自行处理。','按规程执行可选一般性规范，基层主管参照有指导，部门经理参照方向性指导。'],
['结果影响','先明确所评结果，再判断岗位的控制程度。','后勤提供信息，辅助提供重要支持，分摊为直接共同承担，主要为直接控制。'],
['责任规模','按企业确认的责任后果或管理层级判定。','微小对应普通岗，少量参照主管，中级参照中层，大量参照高层。'],
['查表依据','《08.价值薪酬》第14–16、18–19、22–24页。三张矩阵已按规则取值。','沿用 hay-job-evaluation 规则。下拉保留原书最低档“高度常规性”和“有规定”。']
],[21,51,56],[0,1,8])
const pair=(a,b)=>opts[a].flatMap(x=>opts[b].map(y=>x+'／'+y))
function matrix(name,title,axis,rows,cols,data){
const s=sheet(name,[[title],[axis,...cols],...data.map((r,i)=>[rows[i],...r])],[20,...cols.map(()=>13)],[0,1])
s.getRangeByIndexes(1,0,1,cols.length+1).format.rowHeight=40
s.getRangeByIndexes(2,1,rows.length,cols.length).format.horizontalAlignment='center'
return s}
matrix('智能矩阵','01   智能水平    /    专业理论知识 × 管理诀窍 × 人际技能    ·    取中值','专业理论知识',opts[1],pair(2,3),kh)
matrix('思维矩阵','02   解决问题能力    /    思维环境 × 思维难度    ·    取上值','思维环境',opts[4],opts[5],ps).getRange('B3:F10').setNumberFormat('0%')
matrix('责任矩阵','03   职务责任    /    行动自由度 × 责任规模 × 结果影响    ·    取中值','行动自由度',opts[6],pair(8,7),ac)
const g=x=>main.getRange(x)
for(const [range,name,color] of [['A3:C3','岗位与结果','#13364E'],['D3:D3','选类型','#2B6280'],['E3:G3','01    智能水平','#276994'],['H3:I3','02    解决问题','#485793'],['J3:L3','03    职务责任','#146E72'],['M3:Q3','自动查分与权重','#28425C'],['R3:T3','与原评分对比','#47566B']]){
 const r=g(range);if(range!=='D3:D3')r.merge();r.values=[[name]];r.format.fill=color;r.format.horizontalAlignment='center'
}
g('A2:T2').format.rowHeight=25
g('A4:T54').format.horizontalAlignment='center'
g('A5:T54').format.rowHeight=32
for(const addr of ['A5:B54','D5:L54','T5:T54']){g(addr).format.font={color:'#135BB5',size:10};g(addr).format.fill='#EAF4FF'}
for(let i=5;i<=54;i+=2)for(const c of ['A','B','D','T'])g(c+i+':'+(c==='D'?'L':c)+i).format.fill='#F5FAFF'
g('C5:C54').format.fill='#D6F3E9';g('C5:C54').format.font={bold:true,color:'#00624F',size:12}
for(const a of ['C5:C54','R5:S54'])g(a).setNumberFormat('0.00')
for(const a of ['N5:N54','P5:Q54'])g(a).setNumberFormat('0%')
main.freezePanes.freezeRows(4);main.freezePanes.freezeColumns(3)
opts.forEach((values,j)=>{let c='DEFGHIJKL'[j];g(c+'5:'+c+'54').dataValidation={rule:{type:'list',values},allowBlank:true,errorAlert:{style:'stop',title:'选项无效',message:'请从下拉列表选择。'}}})
for(let i=5;i<=54;i++){
const look=(s,end,n,x,y)=>'=IFERROR(INDEX('+s+'!$B$3:$'+end+'$'+n+',MATCH('+x+i+','+s+'!$A$3:$A$'+n+',0),MATCH('+y+','+s+'!$B$2:$'+end+'$2,0)),"")'
g('M'+i+':S'+i).formulas=[[
look('智能矩阵','P',10,'E','F'+i+'&"／"&G'+i),
look('思维矩阵','F',10,'H','I'+i),
look('责任矩阵','Q',11,'J','L'+i+'&"／"&K'+i),
'=IF(D@="上山型",40%,IF(D@="平路型",50%,IF(D@="下山型",70%,"")))',
'=IF(ISNUMBER(P@),1-P@,"")',
'=IF(AND(A@<>"",B@<>"",COUNTIFS(原评分!$A$3:$A$52,A@,原评分!$B$3:$B$52,B@)=1),SUMIFS(原评分!$C$3:$C$52,原评分!$A$3:$A$52,A@,原评分!$B$3:$B$52,B@),"")',
'=IF(COUNT(C@,R@)=2,ROUND(C@-R@,8),"")'].map(x=>x.replaceAll('@',i))]
g('C'+i).formulas=[['=IF(B@="","",IF(COUNT(M@:Q@)=5,M@*(1+N@)*P@+O@*Q@,"待选档"))'.replaceAll('@',i)]]
}

function test(values, expected) {
  g('B5').values = [['Test']]
  g('D5:L5').values = [values]
  w.recalculate()
  assert.equal(g('C5').values[0][0], expected)
}
const sample = ['上山型','高等业务','相关','重要','标准化','中间型','一般性规范','分摊','微小']
test(sample,148.8)
orig.getRange('A3:C4').values=[['A','Test',148.8],['B','Test',172.2]]
for(const [dept,score] of [['A',148.8],['B',172.2]]){
  g('A5').values=[[dept]]
  w.recalculate()
  assert.equal(g('R5').values[0][0],score)
}
orig.getRange('A3:C4').values=[[null,null,null],[null,null,null]]
g('A5').values=[[null]]
sample[6]='有指导'
test(sample,172.2)
sample[6]=null
test(sample,'待选档')
g('B5').values=[[null]]
g('D5:L5').values=[Array(9).fill(null)]
w.recalculate()
await (await SpreadsheetFile.exportXlsx(w)).save(process.argv[2] || 'hay-evaluation.xlsx')
