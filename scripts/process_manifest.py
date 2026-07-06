#!/usr/bin/env python3
from __future__ import annotations

import json
import shutil
import subprocess
import sys
import time
from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.shared import Inches
from PIL import Image


API_BASE = "https://handwrite.sixiangjia.de/api"
DEFAULT_FONT = "李国夫手写体.ttf"
SOFFICE = Path("/Users/luhongzhen/.cache/codex-runtimes/codex-primary-runtime/dependencies/bin/soffice")


@dataclass(frozen=True)
class LessonSpec:
    title: str
    kind: str
    detail: str = ""
    effect: str | None = None
    feature: str | None = None
    improve: str | None = None


@dataclass(frozen=True)
class FileSpec:
    alias: str
    source_path: Path
    lessons: list[LessonSpec]


@dataclass(frozen=True)
class Reflection:
    effect: str
    feature: str
    improve: str


def choose(items: list[str], variant: int) -> str:
    return items[variant % len(items)]


def gen_yoga_balance(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            f"学生基本掌握了{detail}的站姿要求和呼吸配合，多数同学能较稳定完成平衡控制，课堂目标基本达成。",
            f"通过本节课练习，学生对{detail}的动作路线理解较清楚，身体稳定性和专注度都有所提升。",
        ], v),
        choose([
            "本节课采用分解示范、镜面跟练和同伴互评的方式，帮助学生在反复体验中把握平衡要点。",
            "课堂通过动作分层练习与即时纠错相结合，提高了学生对瑜伽基础体位细节的感知能力。",
        ], v),
        choose([
            "部分学生单腿支撑时身体控制仍不够稳定，后续需加强核心练习和呼吸节奏指导，提升动作完整性。",
            "个别学生在站姿延展和重心控制上还有欠缺，后续应增加静态保持练习，进一步规范姿态。",
        ], v),
    )


def gen_yoga_relax(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            f"学生能够基本完成{detail}的脊柱屈伸与放松动作，多数同学能体会到腰背舒展和呼吸放松的效果。",
            f"本节课后，学生对{detail}的动作节奏掌握较为到位，课堂参与积极，练习完成情况较好。",
        ], v),
        choose([
            "本节课通过情境导入、分段示范和舒缓节奏带练，增强了学生对放松类体式练习的接受度。",
            "课堂采用动作体验与感受分享相结合的方式，引导学生把体式练习与缓解疲劳需求联系起来。",
        ], v),
        choose([
            "部分学生在脊柱活动时动作幅度偏小，后续需加强柔韧性铺垫和慢节奏提示，避免动作僵硬。",
            "个别学生呼吸配合还不够自然，后续应增加呼吸引导和重复练习，提高练习质量。",
        ], v),
    )


def gen_theory_health(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对体育锻炼促进心理、生理和社会适应的作用理解较为准确，能够结合自身生活习惯展开思考，课堂目标基本达成。",
            "多数学生能够说出体育锻炼与健康生活方式之间的联系，课堂讨论较主动，知识掌握情况较好。",
        ], v),
        choose([
            "本节课通过案例分析、小组讨论和运动处方设计相结合，增强了理论知识与个人实际之间的联系。",
            "课堂采用视频导入与情境讨论并行的方式，引导学生从自身健康经历出发理解运动价值，互动效果较好。",
        ], v),
        choose([
            "部分学生对理论内容的迁移应用还不够深入，后续需增加生活化案例和课堂检测，帮助其进一步内化健康意识。",
            "个别学生在制定个人锻炼方案时针对性不足，后续应强化任务反馈，提高理论转化为实践的能力。",
        ], v),
    )


def gen_theory_care(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对运动保健、运动卫生和常见损伤处理的核心知识掌握较为完整，能够初步判断基本风险与处理要点。",
            "课堂后多数学生能准确说出运动前后保健要求和常见损伤预防方法，教学目标基本实现。",
        ], v),
        choose([
            "本节课通过损伤案例讲解、RICE原则梳理和中医保健内容融入，提升了课堂的实用性和参与度。",
            "课堂采用问题导入、案例分析和职教云资源辅助，帮助学生将抽象卫生知识转化为可操作的方法。",
        ], v),
        choose([
            "部分学生对应急处理步骤记忆还不够牢固，后续需增加情景模拟和即时问答，强化实际应用能力。",
            "个别学生对中医保健与运动结合的理解仍较表层，后续应补充示范与对照练习，帮助其进一步掌握。",
        ], v),
    )


def gen_baduanjin_intro(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对八段锦的健身价值、动作特点和练习意义有了初步认识，能够说出学习重点和基本要求。",
            "多数学生已建立对八段锦的整体认知，课堂参与度较高，对传统养生功法表现出较强兴趣。",
        ], v),
        choose([
            "本节课通过视频导入、中医养生讲解和职教云资源结合，增强了学生对传统体育文化的认同感。",
            "课堂采用动作观摩与理论说明并行的方式，让学生在理解健身作用的基础上建立学习兴趣。",
        ], v),
        choose([
            "部分学生对功法内涵理解还不够深入，后续需增加动作示范与要点提问，帮助其形成更清晰的认识。",
            "个别学生对呼吸与动作关系关注不足，后续应在入门阶段加强节奏提示，打好基础。",
        ], v),
    )


def gen_baduanjin_forms(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            f"学生基本掌握了{detail}的动作路线和呼吸配合要点，多数同学能按节奏完成练习，课堂目标基本达成。",
            f"通过本节课学习，学生对{detail}的动作顺序和发力要求理解较清楚，练习完成情况较好。",
            f"学生对{detail}的关键动作有了较直观的掌握，课堂参与认真，整体练习效果较为扎实。",
        ], v),
        choose([
            "本节课采用分解示范、口令带练和同伴互看互评相结合的方式，帮助学生及时发现动作细节问题。",
            "课堂把中医养生含义与动作教学同步展开，并通过分组练习提升了学生对动作意图的理解。",
            "本节课通过慢节奏示范、重复跟练和学生展示相结合，增强了学生的动作记忆与参与度。",
        ], v),
        choose([
            "部分学生在肩颈放松、重心转换和呼吸衔接上仍显不足，后续需加强分层指导，进一步规范动作质量。",
            "个别学生存在动作幅度不足和节奏不稳的问题，后续应增加针对性复练，提升连贯性和稳定性。",
            "学生在细节控制上还存在个体差异，后续需强化易错环节提示，防止动作变形。",
        ], v),
    )


def gen_baduanjin_exam(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "通过完整练习与考核，大多数学生能够独立完成整套八段锦动作，动作顺序较清楚，阶段目标基本达成。",
            "本节课考核结果显示，学生整体能较完整展示八段锦动作，课堂纪律和练习投入情况较好。",
        ], v),
        choose([
            "本节课采用分组展示、过程评价和自我回顾相结合的方式，既提高了考核效率，也增强了学生自我纠错意识。",
            "课堂将整套展示与即时点评结合开展，帮助学生在考核中进一步明确动作优缺点。",
        ], v),
        choose([
            "部分学生在动作衔接和节奏控制上仍不够稳定，后续需结合考核结果安排针对性复练。",
            "个别学生完成动作时熟练度不足，后续应重点巩固薄弱环节，提升整套完成质量。",
        ], v),
    )


def gen_badminton_grip_serve(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生基本掌握了正反手握拍和常用发球方法，多数同学能完成简单球性练习，课堂练习积极性较高。",
            "多数学生能够说出握拍与发球的基本要求，并在分组练习中初步完成规范动作，教学目标基本达成。",
        ], v),
        choose([
            "本节课通过比赛视频导入、器材讲解和分组发球练习相结合，帮助学生在体验中理解技术特点。",
            "课堂采用动作示范、徒手模仿和有球练习递进开展，增强了学生对基础技术的掌握效果。",
        ], v),
        choose([
            "部分学生握拍手型不够稳定、发球击球点把握不准，后续需加强分解示范和重复练习。",
            "个别学生发球动作连贯性不足，后续应进一步细化站位和挥拍指导，提高稳定性。",
        ], v),
    )


def gen_badminton_hit_footwork(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对击球动作和基本步法有了较直观认识，多数同学能完成无球挥拍与移动练习，目标基本达成。",
            "本节课后，学生基本掌握了击球发力顺序和场上移动路线，课堂参与认真，练习完成情况较好。",
        ], v),
        choose([
            "课堂通过动作分解示范、口令带练和小组对照练习，帮助学生把击球动作与场上移动衔接起来。",
            "本节课采用示范纠错、分层练习和同伴观察结合的方式，提高了学生发现问题和调整动作的能力。",
        ], v),
        choose([
            "部分学生仍存在顾手不顾脚、移动不到位的问题，后续应加强协调性练习和节奏控制。",
            "个别学生在击球与还原衔接上不够流畅，后续需增加往返步法练习，提升动作连贯性。",
        ], v),
    )


def gen_badminton_tactics(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生能够初步区分单打与双打常用战术思路，并在分组练习中尝试运用前后场和中路配合。",
            "多数学生对单打与双打的基本战术有了初步理解，课堂对抗练习中能尝试简单运用，目标基本达成。",
        ], v),
        choose([
            "本节课通过比赛片段分析、战术讲解和小组对抗练习相结合，提升了学生对配合意识的理解。",
            "课堂把战术讲解与情境对练同步展开，增强了学生对站位选择和协同配合的感受。",
        ], v),
        choose([
            "部分学生战术意识形成较慢，实战中仍存在站位混乱和配合不及时的问题，后续需增加情境化对练。",
            "个别学生在战术执行中判断不够果断，后续应结合即时点评提升临场运用能力。",
        ], v),
    )


def gen_badminton_rules(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对羽毛球场地、记分方法和常见违例有了较清晰认识，多数同学能够辨别基本判罚情形。",
            "通过本节课学习，学生对羽毛球竞赛规则的核心内容掌握较为准确，课堂目标基本实现。",
        ], v),
        choose([
            "本节课将规则讲解与模拟执裁结合开展，让学生在角色体验中理解规则要求，课堂参与度较好。",
            "课堂采用视频案例分析和规则问答相结合的方式，增强了学生对判罚依据的理解。",
        ], v),
        choose([
            "个别学生对发球违例和边线判定掌握还不够准确，后续应补充典型案例和课堂小测。",
            "部分学生在规则记忆上仍不够牢固，后续需通过模拟执裁进一步细化理解。",
        ], v),
    )


def gen_theory_nutrition(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对运动、营养与健康之间的关系理解较为准确，能够结合日常饮食和锻炼习惯进行分析，课堂目标基本达成。",
            "多数学生能够说出科学饮食与运动恢复的基本要求，课堂回答较积极，理论掌握情况较好。",
        ], v),
        choose([
            "本节课通过生活案例、问题导入和营养搭配讨论相结合，增强了知识的现实针对性。",
            "课堂采用案例分析与小组交流并行的方式，引导学生把营养知识与个人健康管理联系起来。",
        ], v),
        choose([
            "部分学生对营养摄入与运动负荷匹配的理解还不够细，后续需增加情境练习和随堂检测。",
            "个别学生在健康饮食规划上仍较笼统，后续应补充可操作示例，提升实际应用能力。",
        ], v),
    )


def gen_theory_olympic(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对奥林匹克运动的发展脉络、宗旨及主要精神有了较清晰认识，课堂参与度较高。",
            "多数学生能够说出奥林匹克运动的重要理念，并能结合赛事欣赏表达个人理解，教学目标基本达成。",
        ], v),
        choose([
            "本节课通过赛事视频导入、历史案例讲解和课堂问答，增强了学生对体育文化的理解与认同。",
            "课堂把奥运精神解读与赛事欣赏结合开展，提升了学生的课堂专注度和互动积极性。",
        ], v),
        choose([
            "部分学生对奥运精神与现实体育行为的联系理解仍不够深入，后续需增加讨论和即时反馈。",
            "个别学生对历史脉络掌握不够完整，后续应通过知识梳理和课后测评进一步巩固。",
        ], v),
    )


def gen_taichi_intro(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对24式太极拳的运动特点、健身价值和学习要求有了初步认识，课堂目标基本达成。",
            "多数学生能够说出24式太极拳的基本特点与练习意义，课堂参与较为主动。",
        ], v),
        choose([
            "本节课通过动作观摩、理论讲解和传统文化融入相结合，增强了学生对太极拳的学习兴趣。",
            "课堂采用视频导入与问题讨论并行的方式，帮助学生建立对太极拳整体内容的初步认知。",
        ], v),
        choose([
            "部分学生对动作内在要求理解还较模糊，后续需加强动作示范和口令提示，打好基础。",
            "个别学生对虚实转换和呼吸配合关注不足，后续应在入门阶段强化节奏引导。",
        ], v),
    )


def gen_taichi_forms(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            f"学生基本掌握了{detail}的动作顺序和重心转换要求，多数同学能够跟随口令完成练习。",
            f"通过本节课学习，学生对{detail}的路线和姿态要点理解较清楚，课堂练习效果较好。",
            f"学生对{detail}的关键动作有了较直观的掌握，整体练习连贯性较前有所提高。",
        ], v),
        choose([
            "课堂采用分解示范、镜面带练和同伴互评的方式，帮助学生及时纠正细节问题。",
            "本节课通过慢动作示范、节奏口令和学生展示结合开展，增强了学生的动作记忆效果。",
            "课堂将动作讲解与传统文化内涵适度融合，提升了学生的学习兴趣和参与主动性。",
        ], v),
        choose([
            "部分学生在虚实转换和上下肢协调上仍显不足，后续需加强分层指导，进一步规范动作质量。",
            "个别学生存在动作节奏偏快、姿态展开不够的问题，后续应增加重复练习和个别提示。",
            "学生在细节控制上仍有差异，后续需围绕重心稳定和手眼配合开展针对性巩固。",
        ], v),
    )


def gen_taichi_exam(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "考核结果显示，多数学生能够较完整完成24式太极拳动作，动作顺序较清楚，课堂目标基本实现。",
            "通过本节课考核，大部分学生已具备独立完成整套动作的能力，阶段学习效果总体较好。",
        ], v),
        choose([
            "本节课采用分组展示、过程记录和即时点评相结合的方式，提高了考核效率和反馈针对性。",
            "课堂将动作展示与自我回顾同步开展，帮助学生在考核中进一步发现自身薄弱环节。",
        ], v),
        choose([
            "部分学生在动作连贯性和神态节奏上还不够稳定，后续需结合考核结果开展针对性复练。",
            "个别学生完成整套动作时熟练度不足，后续应重点巩固易错动作和衔接环节。",
        ], v),
    )


def gen_volleyball_theory(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对排球运动的起源、发展、基本规则和项目特点有了较清晰认识，课堂回答较积极。",
            "多数学生能够说出排球运动的核心知识点，并能结合比赛视频理解项目特点，教学目标基本达成。",
        ], v),
        choose([
            "本节课通过比赛集锦导入、时间线梳理和知识竞答相结合，增强了课堂吸引力和参与度。",
            "课堂采用案例讲解、图示说明和小组讨论并行的方式，帮助学生系统建立排球理论认知。",
        ], v),
        choose([
            "部分学生对场地规格和规则术语记忆还不够牢固，后续需通过课堂小测和图表复盘巩固。",
            "个别学生对位置职责理解仍较模糊，后续应补充示意讲解和情境问答，提升掌握效果。",
        ], v),
    )


def gen_volleyball_compare_rules(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生能够初步区分排球与气排球在场地、人数、得分和违例判罚上的主要差异，课堂目标基本达成。",
            "多数学生对两项运动的核心规则区别掌握较为准确，并能完成基本案例判罚，学习效果较好。",
        ], v),
        choose([
            "本节课通过对照讲解、视频判例和模拟执裁相结合，提高了学生对规则应用的理解深度。",
            "课堂采用规则表对比与情境判罚练习并行的方式，增强了学生的参与感和判断能力。",
        ], v),
        choose([
            "部分学生在轮转和违例判定上仍有混淆，后续需增加案例练习和即时反馈，帮助其进一步厘清规则。",
            "个别学生对两项运动的细节差异记忆不够稳固，后续应结合实操执裁强化运用。",
        ], v),
    )


def gen_volleyball_exam(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "通过本节课考核，多数学生能够完成自垫球、自传球和对垫对传等项目，阶段学习效果较为明显。",
            "考核情况显示，学生整体具备了较基础的控球能力和技术规范意识，课堂目标基本实现。",
        ], v),
        choose([
            "本节课采用量化评分与过程观察相结合的方式，较为客观地反映了学生排球基础技能水平。",
            "课堂在考核前设置规则重申和示范纠错，有效提高了考核秩序与学生的临场发挥质量。",
        ], v),
        choose([
            "部分学生在控球稳定性和动作规范性上仍有短板，后续需结合考核结果开展分层复练。",
            "个别学生考核时心态波动较大，后续应加强模拟练习和针对性纠错，提升稳定性。",
        ], v),
    )


def gen_theory_health_intro(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生能够较准确理解体育、健康与亚健康等基本概念，对大学体育课程的地位和任务有了初步认识。",
            "多数学生已初步建立体育与健康的整体认知，课堂讨论较积极，理论目标基本达成。",
        ], v),
        choose([
            "本节课通过问题导入、案例讨论和视频辅助相结合，引导学生从自身健康状况出发理解课程内容。",
            "课堂采用生活化案例与小组交流并行的方式，增强了学生对体育与健康关系的切身感受。",
        ], v),
        choose([
            "部分学生对健康影响因素的理解还停留在表层，后续需增加即时检测和案例迁移练习。",
            "个别学生在联系自身锻炼现状时分析不够具体，后续应通过任务单引导其深入思考。",
        ], v),
    )


def gen_theory_science(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对体育锻炼的原则、方法及注意事项掌握较为清楚，能够初步进行简单的自我评价与分析。",
            "多数学生能够说出科学锻炼的基本要求，并能结合个人锻炼经历进行课堂分享，目标基本达成。",
        ], v),
        choose([
            "本节课通过问题导入、方法梳理和自评讨论相结合，增强了学生对科学锻炼路径的理解。",
            "课堂采用案例分析与个人计划设计并行的方式，帮助学生把理论知识转化为可执行思路。",
        ], v),
        choose([
            "部分学生在锻炼计划制定上针对性不足，后续需增加分层示例和课后反馈，提高应用能力。",
            "个别学生对自我评价方法掌握不够牢固，后续应通过随堂练习帮助其进一步巩固。",
        ], v),
    )


def gen_bodytest_shape_lung(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生基本掌握了身高、体重和肺活量测试的流程与要求，多数同学能够按规范完成相关操作。",
            "通过本节课学习，学生对身体形态和肺活量测试的意义与方法有了较清晰认识，课堂目标基本达成。",
        ], v),
        choose([
            "本节课通过标准动作示范、分组体验和数据说明相结合，提升了学生对测试规范性的理解。",
            "课堂采用仪器演示与现场体验并行的方式，帮助学生把握测试步骤和注意事项。",
        ], v),
        choose([
            "部分学生在肺活量测试发力和节奏控制上还不够到位，后续需加强示范与个别指导。",
            "个别学生对测试记录和判读标准掌握不够熟练，后续应补充练习与反馈，提升准确性。",
        ], v),
    )


def gen_bodytest_50m_sitreach(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对50米跑和坐位体前屈的测试要求与技术要点掌握较为清楚，多数同学能够规范参与练习。",
            "本节课后，学生基本明确了50米起跑加速和坐位体前屈动作要求，课堂参与情况较好。",
        ], v),
        choose([
            "课堂通过标准动作示范、分组体验和即时纠错相结合，增强了学生对测试规范的理解。",
            "本节课采用跑步动作讲解与柔韧性练习并行的方式，使学生更直观地把握项目要求。",
        ], v),
        choose([
            "部分学生在起跑动作和体前屈发力顺序上仍不够规范，后续需加强专项提示与重复练习。",
            "个别学生柔韧性基础较弱，后续应增加课前准备和拉伸指导，提高完成质量。",
        ], v),
    )


def gen_bodytest_jump_core(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对立定跳远及仰卧起坐/引体向上的测试要求有了较清晰认识，多数同学能够完成规定练习。",
            "本节课中，学生基本掌握了立定跳远摆臂起跳和核心力量项目的动作要求，教学目标基本达成。",
        ], v),
        choose([
            "本节课通过动作分解示范、分组练习和过程评价结合开展，提高了学生对力量项目规范性的关注。",
            "课堂采用示范纠错与分层练习并行的方式，帮助学生更好地把握发力顺序和完成标准。",
        ], v),
        choose([
            "部分学生在起跳发力和核心控制上差异较大，后续需安排针对性练习，提升动作稳定性。",
            "个别学生对技术细节和测试节奏把握还不够准确，后续应增加重复练习和个别辅导。",
        ], v),
    )


def gen_track_short(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生基本掌握了短跑的起跑、摆臂和加速跑要领，多数同学能够按要求完成课堂练习。",
            "通过本节课训练，学生对短跑技术的动作结构理解较清楚，课堂练习参与度较高。",
        ], v),
        choose([
            "本节课通过分解示范、口令带练和分组跑练相结合，增强了学生对短跑节奏的感受。",
            "课堂采用技术讲解与反复实践并行的方式，帮助学生逐步建立正确的短跑动作概念。",
        ], v),
        choose([
            "部分学生在起跑反应和步频控制上仍显不足，后续需加强专项练习，提升动作效率。",
            "个别学生摆臂与下肢配合不够协调，后续应增加无球模仿和针对性纠错。",
        ], v),
    )


def gen_bodytest_longrun(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对长跑项目的节奏控制、呼吸方法和安全要求有了较清晰认识，多数同学能够坚持完成练习。",
            "本节课后，学生基本掌握了长跑中的配速与呼吸调整方法，课堂目标基本达成。",
        ], v),
        choose([
            "课堂通过配速讲解、分组跟跑和过程提醒相结合，帮助学生建立较稳定的长跑节奏感。",
            "本节课采用技术讲解与耐力体验并行的方式，提高了学生对长跑训练方法的理解。",
        ], v),
        choose([
            "部分学生在后程节奏保持和呼吸调整上仍不够稳定，后续需加强耐力训练和个别指导。",
            "个别学生安全意识和自我调节能力有待提高，后续应进一步细化练习强度安排。",
        ], v),
    )


def gen_relay(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生基本掌握了接力跑的交接棒方法和配合要求，多数小组能够完成规定练习，课堂效果较好。",
            "通过本节课学习，学生对接力区配合、起动时机和交接棒节奏有了较清晰的认识。",
        ], v),
        choose([
            "本节课通过分组练习、游戏竞赛和即时纠错相结合，提高了学生参与积极性和协作意识。",
            "课堂采用示范讲解与小组对抗并行的方式，增强了学生对交接棒技术实用性的理解。",
        ], v),
        choose([
            "部分学生在交接棒时机和口令配合上仍不够默契，后续需增加重复练习，提升稳定性。",
            "个别小组交接区节奏把握不准，后续应加强分层指导和针对性训练，减少失误。",
        ], v),
    )


def gen_jump_long(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对跳远助跑、踏跳和落地环节的技术要求有了较清晰认识，多数同学能够完成基本练习。",
            "本节课后，学生基本掌握了跳远项目的助跑节奏和腾空落地要领，课堂目标基本达成。",
        ], v),
        choose([
            "课堂通过动作分解示范、标志点练习和分组体验相结合，提高了学生对跳跃节奏的把握。",
            "本节课采用技术讲解与反复试跳并行的方式，帮助学生理解完整动作结构。",
        ], v),
        choose([
            "部分学生踏跳点把握不稳、落地动作不够完整，后续需加强专项练习和个别纠错。",
            "个别学生助跑与起跳衔接不够流畅，后续应进一步优化练习密度，提升动作连贯性。",
        ], v),
    )


def gen_throwing(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对铅球、实心球项目的基本动作路线和安全要求掌握较为清楚，多数同学能够规范参与练习。",
            "通过本节课学习，学生基本理解了投掷项目的蹬地、转体和出手发力顺序，课堂效果较好。",
        ], v),
        choose([
            "本节课通过动作示范、分解练习和安全提示相结合，增强了学生对投掷技术规范性的重视。",
            "课堂采用递进练习和个别纠错并行的方式，帮助学生逐步建立正确的投掷动作概念。",
        ], v),
        choose([
            "部分学生在转体发力和出手角度上仍不够协调，后续需加强基础力量与技术衔接练习。",
            "个别学生对投掷区域安全要求重视不足，后续应继续强化课堂纪律和安全教育。",
        ], v),
    )


def gen_basketball_rules(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对篮球比赛的基本规则、常见违例和犯规类型掌握较为准确，课堂问答与讨论较积极。",
            "多数学生能够辨别篮球比赛中的常见判罚情形，并初步理解规则在教学比赛中的运用。",
        ], v),
        choose([
            "本节课通过规则讲解、视频案例和教学比赛相结合，增强了学生对判罚依据的理解。",
            "课堂采用案例分析与规则问答并行的方式，提升了学生学习规则内容的参与度。",
        ], v),
        choose([
            "部分学生对细节判罚和比赛组织流程掌握还不够牢固，后续需增加模拟执裁和即时反馈。",
            "个别学生规则理解仍停留在记忆层面，后续应结合实战情境进一步强化运用能力。",
        ], v),
    )


def gen_basketball_move(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生基本掌握了篮球移动中起动、变向和急停的技术要求，多数同学能够完成课堂练习。",
            "通过本节课训练，学生对篮球移动步法的动作结构和应用情境有了较清晰认识。",
        ], v),
        choose([
            "课堂通过动作示范、分组练习和游戏竞赛相结合，提升了学生学习移动技术的积极性。",
            "本节课采用分解讲解与往返练习并行的方式，帮助学生逐步建立正确的步法节奏。",
        ], v),
        choose([
            "部分学生在急停后身体重心控制不足，后续需加强脚步衔接和核心稳定练习。",
            "个别学生变向移动时动作幅度不够，后续应增加专项练习，提高灵活性和稳定性。",
        ], v),
    )


def gen_basketball_shoot(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生基本掌握了篮球投篮的手型、发力和出手连贯性要求，多数同学能完成课堂练习。",
            "本节课后，学生对投篮动作的发力顺序和瞄准意识有了较直观的理解，教学目标基本达成。",
        ], v),
        choose([
            "课堂通过示范讲解、徒手模仿和定点投篮练习相结合，增强了学生对动作细节的关注。",
            "本节课采用分层练习与即时纠错并行的方式，帮助学生逐步提升投篮动作稳定性。",
        ], v),
        choose([
            "部分学生在出手弧线和下肢协同发力上仍不够稳定，后续需加强重复练习和个别指导。",
            "个别学生投篮时手型保持不够规范，后续应围绕击球点和发力节奏持续纠错。",
        ], v),
    )


def gen_basketball_dribble(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对篮球运球的基本手型、身体姿态和控球要求掌握较为清楚，多数同学能够完成练习任务。",
            "通过本节课训练，学生基本建立了低运球与变向运球的动作概念，课堂参与情况较好。",
        ], v),
        choose([
            "本节课通过示范讲解、分组练习和游戏竞赛相结合，提高了学生运球练习的趣味性和有效性。",
            "课堂采用由静到动的递进练习方式，帮助学生逐步提升手感和控球稳定性。",
        ], v),
        choose([
            "部分学生运球时视线下移、手脚配合不够协调，后续需增加专项练习，强化控球能力。",
            "个别学生在变向运球环节稳定性不足，后续应进一步优化练习密度和分层指导。",
        ], v),
    )


def gen_basketball_pass(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生基本掌握了篮球传接球的动作要求和配合要点，多数同学能够完成两人配合练习。",
            "本节课后，学生对传接球的手型、出球路线和接球缓冲有了较清晰认识，目标基本达成。",
        ], v),
        choose([
            "课堂通过动作示范、合作练习和小组竞赛相结合，增强了学生的配合意识和学习兴趣。",
            "本节课采用分解练习与两人互评并行的方式，帮助学生及时发现传接球中的细节问题。",
        ], v),
        choose([
            "部分学生传球力量控制不够稳定、接球缓冲不足，后续需加强配合练习和针对性纠错。",
            "个别学生在移动中传接球的协调性还较弱，后续应增加动态练习，提升实战运用能力。",
        ], v),
    )


def gen_bodytest_general(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对大学生体质健康测评的项目设置、测试要求和基本标准有了较清晰认识，课堂目标基本达成。",
            "多数学生能够说出体质健康测评的主要内容和实施要求，课堂学习态度较认真。",
        ], v),
        choose([
            "本节课通过项目讲解、标准动作示范和问题讨论相结合，引导学生更加关注自身健康状况。",
            "课堂采用教师示范、案例说明和任务思考并行的方式，提高了学生对体测内容的理解深度。",
        ], v),
        choose([
            "部分学生对评分标准与测试细节掌握还不够牢固，后续需增加课堂检测和分项复盘。",
            "个别学生对体测结果与日常锻炼关系认识不够深入，后续应补充数据解读与针对性指导。",
        ], v),
    )


def gen_run_midlong(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生基本掌握了中长跑的摆臂、步频和呼吸配合要求，多数同学能够按节奏完成练习。",
            "本节课后，学生对中长跑配速与耐力分配方法有了较清晰认识，课堂目标基本实现。",
        ], v),
        choose([
            "本节课通过分段练习、节奏提示和分组跟跑相结合，帮助学生建立稳定的跑步节奏感。",
            "课堂采用技术讲解与耐力体验并行的方式，增强了学生对中长跑训练方法的理解。",
        ], v),
        choose([
            "部分学生在后程呼吸调整和节奏保持上仍较薄弱，后续需加强耐力训练和个别指导。",
            "个别学生跑姿放松度不足，后续应增加专项练习，提升动作经济性和稳定性。",
        ], v),
    )


def gen_standing_long_jump(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对立定跳远的预摆、蹬摆和落地动作掌握较为清楚，多数同学能够完成规定练习。",
            "本节课中，学生基本掌握了立定跳远的起跳发力顺序，课堂练习完成情况较好。",
        ], v),
        choose([
            "课堂通过动作示范、分解练习和小组互评相结合，提高了学生对跳跃技术细节的关注度。",
            "本节课采用反复试跳与即时纠错并行的方式，帮助学生逐步提升动作协调性。",
        ], v),
        choose([
            "部分学生摆臂与蹬地配合仍不够协调，后续需加强力量与节奏练习，提升成绩稳定性。",
            "个别学生落地缓冲动作不够完整，后续应进一步强调安全技术和动作规范。",
        ], v),
    )


def gen_medicine_ball(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生基本掌握了实心球投掷的持球姿势、蹬地转体和出手动作要求，课堂目标基本达成。",
            "通过本节课训练，学生对实心球项目的发力顺序和安全要求有了较清晰认识。",
        ], v),
        choose([
            "本节课通过分解示范、徒手模仿和分组练习相结合，帮助学生逐步建立正确的投掷动作。",
            "课堂采用技术讲解与个别纠错并行的方式，提高了学生对投掷动作规范性的重视。",
        ], v),
        choose([
            "部分学生在腰腹协同发力和出手角度上仍显不足，后续需加强专项力量与技术衔接训练。",
            "个别学生安全意识和投掷准备不够充分，后续应继续强化组织管理和动作规范。",
        ], v),
    )


def gen_athletics_rules(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对田径场地分区、项目规则和基本判罚要求有了较清晰认识，课堂目标基本达成。",
            "多数学生能够说出田径主要项目的场地布局和规则要点，课堂学习较为认真。",
        ], v),
        choose([
            "本节课通过图示讲解、规则梳理和课堂问答相结合，增强了学生对田径知识的系统理解。",
            "课堂采用场地示意图与案例说明并行的方式，提高了学生学习规则内容的直观性。",
        ], v),
        choose([
            "部分学生对不同项目规则细节掌握还不够牢固，后续需增加随堂检测和重点复盘。",
            "个别学生对场地标识与判罚依据记忆不够清晰，后续应结合实际场地进一步强化。",
        ], v),
    )


def gen_volleyball_basic(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对发球、垫球、传球、扣球和拦网等基本技术有了初步认识，多数同学能积极参与课堂练习。",
            "本节课后，学生对排球基本技术的动作构成和练习要求理解较清楚，教学目标基本达成。",
        ], v),
        choose([
            "本节课通过动作示范、分步练习和小组竞赛相结合，提升了学生课堂参与度和协作意识。",
            "课堂采用讲解示范与合作练习并行的方式，帮助学生在体验中把握排球技术要点。",
        ], v),
        choose([
            "部分学生在手型控制和动作衔接上仍不够稳定，后续需加强分层指导和针对性练习。",
            "个别学生技术动作完成质量差异较大，后续应优化练习密度，逐步提高技术规范性。",
        ], v),
    )


def gen_volleyball_bump(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生基本掌握了正面双手垫球的准备姿势、击球部位和缓冲动作，多数同学能完成规定练习。",
            "通过本节课学习，学生对正面双手垫球的动作结构理解较为清楚，课堂练习效果较好。",
        ], v),
        choose([
            "本节课通过图片观察、任务单合作和同伴互评相结合，增强了学生学习垫球技术的主动性。",
            "课堂采用分解示范与合作练习并行的方式，帮助学生及时发现并修正手型和击球问题。",
        ], v),
        choose([
            "部分学生垫球时平台不稳定、击球点偏移，后续需加强基础定型和重复练习。",
            "个别学生在连续垫球中控制落点能力较弱，后续应增加针对性练习，提升稳定性。",
        ], v),
    )


def gen_volleyball_spike_block(detail: str, v: int) -> Reflection:
    return Reflection(
        choose([
            "学生对扣球助跑起跳和拦网手型时机有了初步掌握，多数同学能够在练习中完成基本动作。",
            "本节课后，学生对扣球与拦网的技术要求有了较直观认识，课堂参与较积极，目标基本达成。",
        ], v),
        choose([
            "课堂通过示范讲解、分步练习和小组对抗相结合，增强了学生对攻防技术的实战体验。",
            "本节课采用巡回指导与合作练习并行的方式，帮助学生在练习中不断修正动作细节。",
        ], v),
        choose([
            "部分学生在助跑节奏和起跳时机把握上仍不够稳定，后续需加强专项练习，提升动作质量。",
            "个别学生拦网时手臂伸展和空中控制不足，后续应结合力量与协调训练持续改进。",
        ], v),
    )


def build_reflection(kind: str, title: str, detail: str, variant: int) -> Reflection:
    detail_text = detail or title
    generators = {
        "yoga_balance": gen_yoga_balance,
        "yoga_relax": gen_yoga_relax,
        "theory_health": gen_theory_health,
        "theory_care": gen_theory_care,
        "baduanjin_intro": gen_baduanjin_intro,
        "baduanjin_forms": gen_baduanjin_forms,
        "baduanjin_exam": gen_baduanjin_exam,
        "badminton_grip_serve": gen_badminton_grip_serve,
        "badminton_hit_footwork": gen_badminton_hit_footwork,
        "badminton_tactics": gen_badminton_tactics,
        "badminton_rules": gen_badminton_rules,
        "theory_nutrition": gen_theory_nutrition,
        "theory_olympic": gen_theory_olympic,
        "taichi_intro": gen_taichi_intro,
        "taichi_forms": gen_taichi_forms,
        "taichi_exam": gen_taichi_exam,
        "volleyball_theory": gen_volleyball_theory,
        "volleyball_compare_rules": gen_volleyball_compare_rules,
        "volleyball_exam": gen_volleyball_exam,
        "theory_health_intro": gen_theory_health_intro,
        "theory_science": gen_theory_science,
        "bodytest_shape_lung": gen_bodytest_shape_lung,
        "bodytest_50m_sitreach": gen_bodytest_50m_sitreach,
        "bodytest_jump_core": gen_bodytest_jump_core,
        "track_short": gen_track_short,
        "bodytest_longrun": gen_bodytest_longrun,
        "relay": gen_relay,
        "jump_long": gen_jump_long,
        "throwing": gen_throwing,
        "basketball_rules": gen_basketball_rules,
        "basketball_move": gen_basketball_move,
        "basketball_shoot": gen_basketball_shoot,
        "basketball_dribble": gen_basketball_dribble,
        "basketball_pass": gen_basketball_pass,
        "bodytest_general": gen_bodytest_general,
        "run_midlong": gen_run_midlong,
        "standing_long_jump": gen_standing_long_jump,
        "medicine_ball": gen_medicine_ball,
        "athletics_rules": gen_athletics_rules,
        "volleyball_basic": gen_volleyball_basic,
        "volleyball_bump": gen_volleyball_bump,
        "volleyball_spike_block": gen_volleyball_spike_block,
    }
    if kind == "custom":
        raise ValueError("custom kind must be resolved before calling build_reflection")
    if kind not in generators:
        raise KeyError(f"Unsupported lesson kind: {kind}")
    return generators[kind](detail_text, variant)


def curl_json(args: list[str]) -> dict:
    completed = subprocess.run(
        ["curl", "-sS", "--connect-timeout", "10", "--max-time", "120", *args],
        check=True,
        capture_output=True,
        text=True,
    )
    return json.loads(completed.stdout)


def generate_image(text: str, output_path: Path, background_image: Path, font_option: str) -> None:
    submit = curl_json(
        [
            "-X",
            "POST",
            f"{API_BASE}/generate_handwriting",
            "-F",
            f"text={text}",
            "-F",
            f"background_image=@{background_image}",
            "-F",
            "font_size=40",
            "-F",
            "line_spacing=80",
            "-F",
            "fill=0",
            "-F",
            "width=1090",
            "-F",
            "height=320",
            "-F",
            "top_margin=35",
            "-F",
            "bottom_margin=25",
            "-F",
            "left_margin=40",
            "-F",
            "right_margin=40",
            "-F",
            "line_spacing_sigma=0",
            "-F",
            "font_size_sigma=2",
            "-F",
            "word_spacing_sigma=2",
            "-F",
            "end_chars=",
            "-F",
            "perturb_x_sigma=3",
            "-F",
            "perturb_y_sigma=3",
            "-F",
            "perturb_theta_sigma=0.05",
            "-F",
            "word_spacing=1",
            "-F",
            "preview=true",
            "-F",
            f"font_option={font_option}",
            "-F",
            "strikethrough_length_sigma=2",
            "-F",
            "strikethrough_angle_sigma=2",
            "-F",
            "strikethrough_width_sigma=2",
            "-F",
            "strikethrough_probability=0.005",
            "-F",
            "strikethrough_width=8",
            "-F",
            "ink_depth_sigma=30",
            "-F",
            "pdf_save=false",
            "-F",
            "isUnderlined=false",
            "-F",
            "enableEnglishSpacing=false",
            "-F",
            "full_preview=false",
        ]
    )
    task_id = submit["task_id"]
    status_url = f"{API_BASE}/generate_handwriting/task/{task_id}"
    result_url = f"{API_BASE}/generate_handwriting/task/{task_id}/result"
    for _ in range(120):
        status = curl_json([status_url])
        task_status = status.get("task_status")
        task_stage = status.get("task_stage")
        if task_status == "completed" or task_stage == "completed":
            for _retry in range(5):
                try:
                    subprocess.run(
                        [
                            "curl",
                            "-sS",
                            "--connect-timeout",
                            "10",
                            "--max-time",
                            "120",
                            result_url,
                            "-o",
                            str(output_path),
                        ],
                        check=True,
                    )
                    with Image.open(output_path) as image:
                        image.verify()
                    return
                except Exception:
                    output_path.unlink(missing_ok=True)
                    time.sleep(1)
            raise RuntimeError(f"handwrite result download failed: {task_id}")
        if task_status in {"failed", "error"} or task_stage in {"failed", "error"}:
            raise RuntimeError(f"handwrite task failed: {status}")
        time.sleep(1)
    raise TimeoutError(f"handwrite task timeout: {task_id}")


def convert_doc_to_docx(source_path: Path, temp_dir: Path) -> Path:
    out_dir = temp_dir / source_path.stem
    shutil.rmtree(out_dir, ignore_errors=True)
    out_dir.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        [
            str(SOFFICE),
            "--headless",
            "--convert-to",
            "docx",
            "--outdir",
            str(out_dir),
            str(source_path),
        ],
        check=True,
        capture_output=True,
        text=True,
    )
    converted = out_dir / f"{source_path.stem}.docx"
    if not converted.exists():
        raise FileNotFoundError(converted)
    return converted


def find_reflection_tables(doc: Document) -> list[int]:
    indices = []
    for idx, table in enumerate(doc.tables):
        text = "\n".join(" | ".join(cell.text.strip() for cell in row.cells) for row in table.rows)
        if (
            "课后反思" in text
            or ("教学效果" in text and "特色创新" in text and "诊断改进" in text)
            or ("学习效果" in text and "特色创新" in text and "反思改进" in text)
        ):
            indices.append(idx)
    return indices


def find_row_index(table, terms: list[str]) -> int:
    normalized_terms = [term.strip() for term in terms]
    for row_idx, row in enumerate(table.rows):
        row_texts = [cell.text.strip().replace("\n", " / ") for cell in row.cells]
        if any(cell_text in normalized_terms for cell_text in row_texts):
            return row_idx
    for row_idx, row in enumerate(table.rows):
        row_texts = [cell.text.strip().replace("\n", " / ") for cell in row.cells]
        if any(any(term in cell_text for term in terms) for cell_text in row_texts):
            return row_idx
    raise ValueError(f"row not found for {terms}")


def pick_target_cell(row, terms: list[str]):
    texts = [cell.text.strip() for cell in row.cells]
    label_positions = [idx for idx, text in enumerate(texts) if any(term in text for term in terms)]
    if label_positions:
        start = max(label_positions) + 1
        for idx in range(start, len(row.cells)):
            if not texts[idx]:
                return row.cells[idx]
    for idx, text in enumerate(texts):
        if not text:
            return row.cells[idx]
    return row.cells[-1]


def clear_cell(cell) -> None:
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.clear()


def cell_width_inches(cell) -> float:
    width = getattr(cell, "width", None)
    if not width:
        return 4.25
    return max(3.6, min(4.25, (width / 914400) * 0.9))


def output_path_for(source_path: Path, output_suffix: str) -> Path:
    suffix = output_suffix or "_教学反思手写版"
    return source_path.with_name(f"{source_path.stem}{suffix}.docx")


def image_path(work_dir: Path, file_alias: str, lesson_index: int, label: str) -> Path:
    file_dir = work_dir / "generated_images" / file_alias
    file_dir.mkdir(parents=True, exist_ok=True)
    return file_dir / f"{lesson_index:02d}_{label}.png"


def insert_reflections(
    input_docx: Path,
    output_docx: Path,
    file_spec: FileSpec,
    work_dir: Path,
) -> None:
    doc = Document(str(input_docx))
    reflection_tables = find_reflection_tables(doc)
    if len(reflection_tables) != len(file_spec.lessons):
        raise ValueError(
            f"{file_spec.alias}: lesson count mismatch, tables={len(reflection_tables)}, lessons={len(file_spec.lessons)}"
        )

    label_map = [
        ("effect", ["学习效果", "教学效果"]),
        ("feature", ["特色创新"]),
        ("improve", ["反思改进", "诊断改进"]),
    ]

    for lesson_idx, table_idx in enumerate(reflection_tables, start=1):
        table = doc.tables[table_idx]
        for key, terms in label_map:
            row_idx = find_row_index(table, terms)
            cell = pick_target_cell(table.rows[row_idx], terms)
            clear_cell(cell)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_before = 0
            paragraph.paragraph_format.space_after = 0
            image_label = {
                "effect": "学习效果",
                "feature": "特色创新",
                "improve": "反思改进",
            }[key]
            img_path = image_path(work_dir, file_spec.alias, lesson_idx, image_label)
            run = paragraph.add_run()
            run.add_picture(str(img_path), width=Inches(cell_width_inches(cell)))

    doc.save(str(output_docx))


def load_manifest(path: Path) -> tuple[Path, Path, str, str, list[FileSpec]]:
    payload = json.loads(path.read_text(encoding="utf-8"))
    work_dir = Path(payload["work_dir"]).expanduser().resolve()
    background_image = Path(payload["background_image"]).expanduser().resolve()
    output_suffix = payload.get("output_suffix", "_教学反思手写版")
    font_option = payload.get("font_option", DEFAULT_FONT)
    files: list[FileSpec] = []
    for item in payload["files"]:
        lessons = [
            LessonSpec(
                title=lesson["title"],
                kind=lesson["kind"],
                detail=lesson.get("detail", ""),
                effect=lesson.get("effect"),
                feature=lesson.get("feature"),
                improve=lesson.get("improve"),
            )
            for lesson in item["lessons"]
        ]
        files.append(
            FileSpec(
                alias=item["alias"],
                source_path=Path(item["source_path"]).expanduser().resolve(),
                lessons=lessons,
            )
        )
    return work_dir, background_image, output_suffix, font_option, files


def resolve_reflection(lesson: LessonSpec, variant: int) -> Reflection:
    if lesson.kind == "custom":
        if not lesson.effect or not lesson.feature or not lesson.improve:
            raise ValueError(f"{lesson.title}: custom lesson requires effect/feature/improve")
        return Reflection(lesson.effect, lesson.feature, lesson.improve)
    return build_reflection(lesson.kind, lesson.title, lesson.detail, variant)


def main() -> None:
    if len(sys.argv) != 2:
        print("Usage: process_manifest.py /abs/path/to/manifest.json", file=sys.stderr)
        raise SystemExit(1)

    manifest_path = Path(sys.argv[1]).expanduser().resolve()
    work_dir, background_image, output_suffix, font_option, files = load_manifest(manifest_path)
    temp_dir = work_dir / "temp"
    report_rows = []
    total_lessons = 0
    total_images = 0
    outputs = []

    work_dir.mkdir(parents=True, exist_ok=True)
    temp_dir.mkdir(parents=True, exist_ok=True)

    for file_spec in files:
        source = file_spec.source_path
        input_docx = convert_doc_to_docx(source, temp_dir) if source.suffix.lower() == ".doc" else source
        output_docx = output_path_for(source, output_suffix)

        for lesson_index, lesson in enumerate(file_spec.lessons, start=1):
            reflection = resolve_reflection(lesson, lesson_index - 1)
            report_rows.append(
                {
                    "file_alias": file_spec.alias,
                    "index": lesson_index,
                    "title": lesson.title,
                    "effect": reflection.effect,
                    "feature": reflection.feature,
                    "improve": reflection.improve,
                }
            )
            for label, text in [
                ("学习效果", reflection.effect),
                ("特色创新", reflection.feature),
                ("反思改进", reflection.improve),
            ]:
                out_img = image_path(work_dir, file_spec.alias, lesson_index, label)
                if out_img.exists():
                    try:
                        with Image.open(out_img) as image:
                            image.verify()
                    except Exception:
                        out_img.unlink(missing_ok=True)
                        generate_image(text, out_img, background_image, font_option)
                else:
                    generate_image(text, out_img, background_image, font_option)
                total_images += 1

        insert_reflections(input_docx, output_docx, file_spec, work_dir)
        outputs.append(str(output_docx))
        total_lessons += len(file_spec.lessons)

    report_md = ["# Reflection Report", ""]
    grouped: dict[str, list[dict]] = {}
    for row in report_rows:
        grouped.setdefault(row["file_alias"], []).append(row)
    for alias, rows in grouped.items():
        report_md.append(f"## {alias}")
        report_md.append("")
        for row in rows:
            report_md.append(f"第{row['index']}份教案：{row['title']}")
            report_md.append(f"学习效果：{row['effect']}")
            report_md.append(f"特色创新：{row['feature']}")
            report_md.append(f"反思改进：{row['improve']}")
            report_md.append("")

    (work_dir / "reflection_report.md").write_text("\n".join(report_md), encoding="utf-8")
    (work_dir / "manifest.resolved.json").write_text(json.dumps(grouped, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"total_lessons={total_lessons}")
    print(f"total_images={total_images}")
    for output in outputs:
        print(f"output={output}")
    print(f"report={work_dir / 'reflection_report.md'}")


if __name__ == "__main__":
    main()
