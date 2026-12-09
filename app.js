/* MDP Management - plain JavaScript. Formula mapping follows the uploaded "MDP Calc" worksheet. */
"use strict";
const KEY="mdp-calc-app-v1";
const DEFAULT_PRICE=Object.freeze({m1:110.65,m2:110.65,hsd:98.61,power:120.58});
const H_NAMES=["Phone Pe","Phone Pe Night","ATM","HP Pay","T.T","Diesel Bhatta","Commission","Other"];
const P_NAMES=["Phone Pe","ATM","HP Pay","T.T","Commisson","Other"];
const $=id=>document.getElementById(id);
const n=id=>{const v=Number($(id)?.value??0);return Number.isFinite(v)?v:0};
const price=(id,fallback)=>{const v=Number($(id)?.value);return Number.isFinite(v)&&v>=0?v:fallback};
const r2=v=>Math.round((v+Number.EPSILON)*100)/100;
const fmt=v=>new Intl.NumberFormat("en-IN",{style:"currency",currency:"INR",minimumFractionDigits:2,maximumFractionDigits:2}).format(r2(v));
const today=()=>new Date().toISOString().slice(0,10);
let defaults={};
function buildRows(id,names,prefix){const body=$(id);names.forEach((name,i)=>{const tr=document.createElement("tr"),td1=document.createElement("td"),td2=document.createElement("td"),input=document.createElement("input");td1.textContent=name;input.id=`${prefix}${i}`;input.type="number";input.min="0";input.step="any";input.value="0";input.className="input input-blue";input.setAttribute("aria-label",`${name} amount`);input.addEventListener("input",calculate);td2.append(input);tr.append(td1,td2);body.append(tr);});}
function expenseTotal(prefix,names){return names.reduce((sum,_,i)=>sum+n(`${prefix}${i}`),0);}
function calculate(){
 const m1read=n("m1p1")+n("m1p2")-n("m1o1")-n("m1o2"),m1net=m1read-n("m1test"),m1total=m1net*price("m1price",DEFAULT_PRICE.m1);
 const m2read=n("m2p")-n("m2o"),m2net=m2read-n("m2test"),m2total=m2net*price("m2price",DEFAULT_PRICE.m2);
 const hread=n("hp1")+n("hp2")-n("ho1")-n("ho2"),hnet=hread-n("htest"),htotal=hnet*price("hprice",DEFAULT_PRICE.hsd);
 const pread=n("pp")-n("po"),pnet=pread-n("ptest"),ptotal=pnet*price("pprice",DEFAULT_PRICE.power);
 const hTotalReading=m1total+htotal;
 const hBalanceCash=hTotalReading-["hc1","hc2","hc3","hc4"].reduce((s,id)=>s+n(id),0);
 const hExpenses=expenseTotal("he",H_NAMES),hPreCash=hBalanceCash-hExpenses,hFinal=hPreCash-n("hcash");
 const pTotalReading=m2total+ptotal;
 const pBalanceCash=pTotalReading-["pc1","pc2","pc3","pc4"].reduce((s,id)=>s+n(id),0);
 const pExpenses=expenseTotal("pe",P_NAMES),pPreCash=pBalanceCash-pExpenses,pFinal=pPreCash-n("pcash");
 const phonePeSummary=n("pe0")+n("he0");
 const values={m1read,m1net,m1total,m2read,m2net,m2total,hread,hnet,htotal,pread,pnet,ptotal,hTotalReading,hBalanceCash,hExpenses,hPreCash,hFinal,pTotalReading,pBalanceCash,pExpenses,pPreCash,pFinal,phonePeSummary};
 const text=(id,v)=>{const el=$(id);if(el)el.textContent=v;};
 [["m1reading",m1read],["m1net",m1net],["m2reading",m2read],["m2net",m2net],["hreading",hread],["hnet",hnet],["preading",pread],["pnet",pnet]].forEach(([id,v])=>text(id,r2(v).toFixed(2)));
 [["m1total",m1total],["m2total",m2total],["htotal",htotal],["ptotal",ptotal],["sMdp1",hTotalReading],["sMdp2",pTotalReading],["hTotalReading",hTotalReading],["hBalanceCash",hBalanceCash],["hExpenses",hExpenses],["hPreCash",hPreCash],["hFinal",hFinal],["sHsd",hFinal],["pTotalReading",pTotalReading],["pBalanceCash",pBalanceCash],["pExpenses",pExpenses],["pPreCash",pPreCash],["pFinal",pFinal],["sPower",pFinal],["hExpenseTotal",hExpenses],["hExpenseFoot",hExpenses],["pExpenseTotal",pExpenses],["pExpenseFoot",pExpenses]].forEach(([id,v])=>text(id,fmt(v)));
 // Excel T4 = N22 + G22: first Phone Pe amount on each side only.
 text("phonePe",fmt(phonePeSummary));
 ["sHsd","sPower","hFinal","pFinal"].forEach(id=>$(id).classList.toggle("negative",Number($(id).textContent.replace(/[^\d.-]/g,""))<0));
 save();
 return values;
}
function readStore(){try{const raw=JSON.parse(localStorage.getItem(KEY)||"{}");if(raw&&typeof raw==="object"&&raw.byDate&&typeof raw.byDate==="object")return raw;const d=$("calculationDate")?.value||today();if(raw&&typeof raw==="object"&&Object.keys(raw).length)return{byDate:{[d]:raw},lastDate:d};}catch(e){}return{byDate:{},lastDate:null};}
function stateFromInputs(){const state={};document.querySelectorAll("input").forEach(el=>{if(el.id&&el.id!=="calculationDate")state[el.id]=el.value;});return state;}
function applyState(state){document.querySelectorAll("input").forEach(el=>{if(!el.id||el.id==="calculationDate")return;el.value=state?.[el.id]??defaults[el.id]??"0";});}
function save(){try{const d=$("calculationDate")?.value||today(),store=readStore();store.byDate[d]=stateFromInputs();store.lastDate=d;localStorage.setItem(KEY,JSON.stringify(store));const s=$("saveStatus");if(s)s.textContent="";}catch(e){const s=$("saveStatus");if(s)s.textContent="";}}
function restore(date){try{const d=date||$("calculationDate")?.value||today(),store=readStore();applyState(store.byDate[d]);if(store.lastDate!==d){store.lastDate=d;localStorage.setItem(KEY,JSON.stringify(store));}}catch(e){console.warn("Saved data could not be restored",e);applyState();}}
function reset(){if(!confirm("Clear all employee entries saved in this browser?"))return;document.querySelectorAll("input.input-blue").forEach(el=>{if(el.type==="date")el.value=new Date().toISOString().slice(0,10);else el.value="0";});localStorage.removeItem(KEY);calculate();toast("All entries cleared.");}
let toastTimer;function toast(msg){const el=$("toast");el.textContent=msg;el.classList.add("show");clearTimeout(toastTimer);toastTimer=setTimeout(()=>el.classList.remove("show"),2200);}
function init(){buildRows("hExpenseRows",H_NAMES,"he");buildRows("pExpenseRows",P_NAMES,"pe");document.querySelectorAll("input").forEach(el=>{if(el.id&&el.id!=="calculationDate")defaults[el.id]=el.value;});const store=readStore(),dateEl=$("calculationDate");if(dateEl){dateEl.value=store.lastDate||today();restore(dateEl.value);}else restore(today());document.querySelectorAll("input").forEach(el=>{if(el.id==="calculationDate")el.addEventListener("change",()=>{restore(el.value);calculate();});else el.addEventListener("input",calculate);});const resetBtn=$("resetButton");if(resetBtn)resetBtn.addEventListener("click",reset);const printBtn=$("printButton");if(printBtn)printBtn.addEventListener("click",()=>window.print());calculate();}
document.addEventListener("DOMContentLoaded",init);
