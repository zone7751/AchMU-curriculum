const fs=require('fs');
eval(fs.readFileSync(process.argv[2] || require('path').join(__dirname,'../src/Code.gs'),'utf8').replace(/^const /gm,'var '));
const H={program:["program_index","abbr","duration_years"],
curriculum:["curriculum_code","program_index","year","effective_date","approved_date","decision_no","required_elective_credits","approved_total_credits","benchmark_total_credits","status","locked_by","locked_at"],
department:["dept_code"],cohort:["cohort_code","academic_year","curriculum_code"],
curriculum_course:["id","curriculum_code","course_code","name_mn","name_en","semester","lecture_h","seminar_h","practice_h","self_study_h","total_h","course_type","course_group","dept_code","credit_source","credit_rule","credit_override","credit_override_note"],
course:["course_code","name_mn","name_en","dept_code","prereq_codes"],change_log:["timestamp","user","sheet","record_id","field","old_value","new_value","reason"],user:["email","role"]};
const cc=(code,name,sem,type,group,L,S,P,SS,extra)=>Object.assign({id:1,curriculum_code:'2021-000001',course_code:code,name_mn:name,name_en:name+' EN',semester:sem,lecture_h:L,seminar_h:S,practice_h:P,self_study_h:SS,total_h:L+S+P+SS,course_type:type,course_group:group,dept_code:'DEP',credit_source:'',credit_rule:'',credit_override:'',credit_override_note:''},extra||{});
function base(){return{
program:[{program_index:'000001',abbr:'ТСТ',duration_years:1}],
curriculum:[{curriculum_code:'2021-000001',program_index:'000001',year:2021,effective_date:'2021-09-01',approved_date:'2021-06-01',decision_no:'A/1',required_elective_credits:2,approved_total_credits:6,benchmark_total_credits:6,status:'Батлагдсан',locked_by:'a@x',locked_at:'2021-06-01'}],
department:[{dept_code:'DEP'}],cohort:[{cohort_code:'C1',academic_year:'2026-2027',curriculum_code:'2021-000001'}],
curriculum_course:[cc('AAA101','Нэг',1,'Заавал','Ерөнхий суурь',16,0,32,48),cc('ELA101','Сонгон А',1,'Сонгон','Ерөнхий суурь',16,0,32,48),cc('ELB101','Сонгон Б',1,'Сонгон','Ерөнхий суурь',16,0,32,48),cc('BBB102','Хоёр',2,'Заавал','Мэргэжлийн суурь',16,0,32,48)],
course:[{course_code:'AAA101',name_mn:'Нэг',name_en:'Нэг EN',dept_code:'DEP',prereq_codes:''},{course_code:'ELA101',dept_code:'DEP'},{course_code:'ELB101',dept_code:'DEP'},{course_code:'BBB102',dept_code:'DEP',prereq_codes:''}],
change_log:[{timestamp:'2021-05-01',user:'a@x',sheet:'curriculum_course',record_id:'2021-000001 / AAA101',field:'lecture_h'}],
user:[{email:'a@x',role:'Админ'}]};}
const toD=b=>{const D={};Object.keys(H).forEach(k=>D[k]=[H[k]].concat(b[k].map(o=>H[k].map(c=>o[c]===undefined?'':o[c]))));return D;};
const ST={lecture_h_per_credit:16,contact_h_per_credit:32,summer_h_per_credit:80,self_per_lecture_h:2,self_per_contact_h:0.5,benchmark_tolerance:0,max_course_credits:6};
const run=(b,st)=>runChecks_(toD(b),Object.assign({},ST,st||{}));
const clean=run(base());
console.log('base findings:',clean.length,clean.map(r=>r[0]+' '+r[5]));
const cases={
'D-01':b=>b.department.push({dept_code:'DEP'}),
'D-02':b=>b.cohort[0].curriculum_code='2099-000001',
'D-03':b=>b.curriculum_course.push(cc('AAA101','Нэг',2,'Заавал','Ерөнхий суурь',16,0,32,48)),
'D-04':b=>b.curriculum_course[0].course_group='',
'D-05':b=>{b.curriculum_course[0].seminar_h='abc';},
'D-06':b=>b.curriculum_course[0].total_h=999,
'D-07':b=>b.curriculum_course[0].course_type='Заавал биш',
'D-08':b=>{b.curriculum[0].year=2020;},
'D-09':b=>b.curriculum_course[3].semester=3,
'D-10':b=>{b.curriculum_course[0].course_code='aa1';b.course.push({course_code:'aa1',dept_code:'DEP'});},
'L-01':b=>{b.curriculum.push(Object.assign({},b.curriculum[0],{curriculum_code:'2022-000001',year:2022,status:'Төсөл'}));b.curriculum_course.push(cc('AAA101','Нэг өөр',1,'Заавал','Ерөнхий суурь',16,0,32,48,{curriculum_code:'2022-000001'}));},
'L-02':b=>{b.curriculum.push(Object.assign({},b.curriculum[0],{curriculum_code:'2022-000001',year:2022,status:'Төсөл'}));b.curriculum_course.push(cc('AAA101','Нэг',1,'Заавал','Ерөнхий суурь',32,0,0,64,{curriculum_code:'2022-000001'}));},
'L-03':b=>{b.curriculum_course[3].name_mn='Нэг';},
'L-04':b=>{b.course[0].prereq_codes='BBB102';},
'L-05':b=>{b.curriculum_course[2].course_group='Мэргэшүүлэх';},
'L-06':b=>{b.curriculum_course.splice(2,1);},
'L-07':b=>{b.curriculum_course[0].name_en='';},
'L-08':b=>{Object.assign(b.curriculum_course[0],{lecture_h:20,self_study_h:56,total_h:20+32+56});},
'L-09':b=>{Object.assign(b.curriculum_course[0],{lecture_h:8,practice_h:0,self_study_h:16,total_h:24});},
'L-10':b=>{b.curriculum_course[0].self_study_h=10;},
'L-11':b=>{b.curriculum_course[0].course_code='AAA301';b.course.push({course_code:'AAA301',dept_code:'DEP'});},
'L-12':b=>{b.curriculum_course[0].credit_source=3;},
'L-13':b=>{b.curriculum_course[0].credit_override=2;},
'B-01':b=>{b.curriculum[0].benchmark_total_credits=4;},
'B-02':b=>{b.curriculum[0].benchmark_total_credits=10;},
'B-03':[b=>{},{max_credits_per_semester:1}],
'B-04':b=>{b.program[0].duration_years=2;b.curriculum_course.push(cc('CCC201','Гурав',3,'Заавал','Мэргэшүүлэх',16,0,32,48),cc('DDD202','Дөрөв',4,'Заавал','Мэргэшүүлэх',48,0,96,192));b.course.push({course_code:'CCC201',dept_code:'DEP'},{course_code:'DDD202',dept_code:'DEP'});},
'B-05':[b=>{},{min_pct_general:90}],
'B-06':b=>{b.curriculum_course.splice(3,1);},
'P-01':b=>{b.change_log.push({timestamp:'2021-07-01',user:'a@x',sheet:'curriculum_course',record_id:'2021-000001 / AAA101',field:'lecture_h'});},
'P-02':b=>{b.curriculum[0].decision_no='';},
'P-03':b=>{b.curriculum[0].approved_total_credits=7;},
'P-04':b=>{b.curriculum.push(Object.assign({},b.curriculum[0],{curriculum_code:'2021-000001-v2'}));},
'P-05':b=>{b.curriculum[0].status='Төсөл';},
'P-06':b=>{b.change_log.push({timestamp:'2021-05-02',user:'z@x',sheet:'course',record_id:'AAA101',field:'name_mn'});},
};
let ok=0;const ids=Object.keys(cases);
ids.forEach(id=>{const c=Array.isArray(cases[id])?cases[id]:[cases[id],{}];const b=base();c[0](b);const r=run(b,c[1]);
 const hit=r.filter(x=>x[0]===id);const pass=hit.length>0&&!clean.some(x=>x[0]===id);if(pass)ok++;
 console.log(pass?'OK ':'FAIL',id,hit.length?hit[0][1]+': '+hit[0][5]:'(илрээгүй)');});
console.log(`${ok}/${ids.length}`);
if (ok !== ids.length || clean.length) process.exit(1);
