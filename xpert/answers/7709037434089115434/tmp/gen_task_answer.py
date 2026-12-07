#!/usr/bin/env python3
# 通用 answer.json 生成器：spec.json -> answer.json（94行，与通过案例 schema 一致）
# spec 字段: tid, s2, s3, industry, skill_desc, roles, ability, prompt, attach_list,
#            long_attach1, steps, golden, deliverable, long_attach2, rubrics[[7元组]x10], online(bool)
import json, sys

def build(spec, out):
    TID=spec['tid']; S2=spec['s2']; S3=spec['s3']; IND=spec.get('industry','零售电商')
    rows=[]
    def add(sec,field,typ,content,grp=None):
        rows.append({'题目ID':TID,'industry':IND,'二级Skill':S2,'三级Skill':S3,
                     '题目状态':'待领取','所属大节':sec,'分组':grp,'字段':field,'类型':typ,'内容':content})
    # 技能层级 5
    for f,v in [('行业',IND),('二级skill',S2),('skill描述',spec['skill_desc']),('对应岗位',spec['roles']),('三级skill',S3)]:
        add('技能层级',f,'meta',v)
    # 能力选择 1
    add('能力选择','本 Task 对应的 Skill 能力（多选）','checkbox',spec['ability'])
    # 提示词与附件 3
    add('提示词与附件','提示词','textarea',spec['prompt'])
    add('提示词与附件','提示词附件','file',spec['attach_list'])
    add('提示词与附件','长附件必要性说明1','textarea',spec['long_attach1'])
    # 理想执行与理想回复 4
    steps = spec['steps']
    if isinstance(steps, list):
        steps = '\n\n'.join(f'Step {i+1}｜{s}' for i, s in enumerate(steps))
    add('理想执行与理想回复','理想执行步骤（Ideal Steps）','textarea',steps)
    add('理想执行与理想回复','理想回复文本（golden response）','textarea',spec['golden'])
    add('理想执行与理想回复','理想回复附件','file',spec['deliverable'])
    add('理想执行与理想回复','长附件必要性说明2','textarea',spec['long_attach2'])
    # 评分标准 70 = 10 rubrics × 7 子字段
    SUB=['核心判分点','达标标准','专业判断说明','依据来源与位置','数值与容差','合理替代或判定边界','核心失败候选及原因']
    # 每条 rubric: (核心判分点, 达标标准, 专业判断说明, 依据来源与位置, 数值与容差, 合理替代或判定边界, 核心失败候选及原因)
    for i,r in enumerate(spec['rubrics'],1):
        grp=f'rubrics{i}｜必需项' if i<10 else 'rubrics10｜加分项'
        assert len(r)==7, f'rubric{i} needs 7 fields'
        for j,fname in enumerate(SUB):
            add('评分标准',fname,'rubric',r[j],grp)
    # 豆包 9
    for f,t in [('模型版本确认','checkbox'),('豆包工作任务模式（2.1 Pro）输出文本','textarea'),
                ('豆包工作任务模式（2.1 Pro）回答分享链接','textarea'),('豆包工作任务模式（2.1 Pro）回答反馈链接','textarea'),
                ('豆包工作任务模式（2.1 Pro）输出附件','file'),('难度','radio'),
                ('豆包工作任务模式（2.1 Pro）回答评级','radio'),('豆包工作任务模式（2.1 Pro）回答评价','textarea'),
                ('豆包工作任务模式（2.1 Pro）模型运行时长','radio')]:
        add('豆包工作任务模式（2.1 Pro）',f,t,'')
    # 联网 2
    add('联网要求','是否需要联网','radio','是' if spec.get('online') else '否')
    add('联网要求','联网信息是否有时间限制','radio','是' if spec.get('online') else '否')
    json.dump(rows,open(out,'w'),ensure_ascii=False,indent=1)
    print(out,'rows:',len(rows))

if __name__=='__main__':
    spec=json.load(open(sys.argv[1]))
    build(spec, sys.argv[2])
