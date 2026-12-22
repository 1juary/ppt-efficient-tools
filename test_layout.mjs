import {readFileSync} from "node:fs"
import {createInterpreter} from "vba-interpreter"
import {parseModule} from "vba-interpreter/lang"
import assert from "node:assert/strict"
const src=readFileSync("JTCore.bas","utf8").replaceAll("\r","")
assert.deepEqual(parseModule(src.replaceAll("\n","\r\n")).diagnostics,[])
function part(first,last) {
 const a=src.indexOf(first), b=src.indexOf(last,a)
 assert(a>=0 && b>a,first)
 return src.slice(a,b)
}
// Execute the VBA calculation block verbatim; no PowerPoint UI or write operations.
const calc=part('    If mode = "G" Then\n        ReDim colWidth','        CheckFrame b(i)')+'    Next'
const decl=part('    Dim mode As String, dx As Double','    StopBrush')
const sizes=[[40,25],[48,26],[50,25],[56,32],[60,32]]
const data=sizes.map(([w,h],i)=>'a('+(i+1)+').w = '+w+' * PTMM: a('+(i+1)+').h = '+h+' * PTMM').join('\n')
const tests=['G','X','Y'].flatMap(mode=>[0,35].map(mm=>[mode,mm]))
const text=[
'Option Explicit',part('Private Type Frame','Private copyFrames'),part('Private Const PTMM','Public Sub JTClose'),
part('Private Function Smaller','Private Function AskValue'),
'Public Sub RunCases()',...tests.map(([mode,mm])=>'TryCase "'+mode+'", '+mm),'End Sub',
'Private Sub TryCase(ByVal testMode As String, ByVal testMM As Double)',decl,
'Dim a(1 To 5) As Frame, b(1 To 5) As Frame, n As Long, i As Long',
'n = 5: cols = 3: mode = testMode: mm = testMM: dx = 5: dy = 4',data,
'For i = 1 To n','b(i).w = a(i).w: b(i).h = a(i).h','Next',calc,
'For i = 1 To n','Debug.Print b(i).x / PTMM; ","; b(i).y / PTMM; ","; b(i).w / PTMM; ","; b(i).h / PTMM','Next','End Sub'
].join('\r\n').replace(/\r?\n/g,'\r\n')
const output=[]
const p=createInterpreter({modules:[{name:'Layout',kind:'standard',source:text}],session:{debug:{print:x=>output.push(x)}}})
const r=await p.run('RunCases')
p.dispose()
assert.equal(r.status,'completed',JSON.stringify(r).slice(0,500))
assert.equal(output.length,tests.length*5)
for (const [mode,mm] of tests) {
 const rows=output.splice(0,5).map(s=>s.split(',').map(Number))
 const eq=(x,y)=>assert(Math.abs(x-y)<0.001, x+' vs '+y)
 for(const [i,[x,y,w,h]] of rows.entries()){
  eq(w,mode==='G' && mm ? mm : sizes[i][0])
  eq(h,w*sizes[i][1]/sizes[i][0])
  if(mode==='G'){
   eq(x,[0,(mm||56)+5,(mm||56)+(mm||60)+10][i%3])
   eq(y,i<3?0:Math.max(...rows.slice(0,3).map(q=>q[3]))+4)
  } else {
   eq(x,mode==='X' && i ? rows[i-1][0]+rows[i-1][2]+5:0)
   eq(y,mode==='Y' && i ? rows[i-1][1]+rows[i-1][3]+4:0)
  }
 }
}
console.log('PASS: VBA syntax and 30 object layouts (isolated VBA interpreter)')
