const query=document.querySelector<HTMLInputElement>("#task-query")!;
const host=document.querySelector<HTMLSelectElement>("#task-host")!;
const tasks=[...document.querySelectorAll<HTMLElement>("[data-task]")];
function filter() {
  const words=query.value.trim().toLowerCase().split(/\s+/).filter(Boolean);
  let visible=0;
  for(const task of tasks) {
    const agentEligible=task.dataset.policy==="read"||task.dataset.policy==="tracked";
    task.hidden=!words.every(word=>task.dataset.search!.includes(word))||(host.value==="agent"&&!agentEligible);
    if(!task.hidden) visible++;
  }
  document.querySelector("#task-count")!.textContent=`${visible} of ${tasks.length} tasks. Each has a separate bridge and proof boundary.`;
  document.querySelector<HTMLElement>("#no-results")!.hidden=visible!==0;
}
query.addEventListener("input",filter);host.addEventListener("change",filter);
document.querySelector("#clear-filter")!.addEventListener("click",()=>{query.value="";host.value="all";filter();query.focus();});
document.querySelector<HTMLElement>("#filters")!.hidden=false;
for(const button of document.querySelectorAll<HTMLButtonElement>("[data-copy]")) {
  button.hidden=false;
  button.addEventListener("click",async()=>{
    const code=document.getElementById(button.dataset.copy!)!;
    try {await navigator.clipboard.writeText(code.textContent!);document.querySelector("#copy-status")!.textContent="Code copied. Helpers are in the complete source files.";}
    catch {const range=document.createRange();range.selectNodeContents(code);const selection=getSelection();selection?.removeAllRanges();selection?.addRange(range);document.querySelector("#copy-status")!.textContent="Clipboard access is unavailable. Code selected for manual copy.";}
  });
}
for(const pre of document.querySelectorAll("pre")) pre.addEventListener("keydown",event=>{
  if(event.target!==pre||event.altKey||event.ctrlKey||event.metaKey||event.shiftKey)return;
  if(event.key==="ArrowRight")pre.scrollLeft+=60;else if(event.key==="ArrowLeft")pre.scrollLeft-=60;else if(event.key==="Home")pre.scrollLeft=0;else if(event.key==="End")pre.scrollLeft=pre.scrollWidth;else return;
  event.preventDefault();
});
