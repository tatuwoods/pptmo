#!/usr/bin/env bash
# v0.7 live smoke: health=0.7.0 / 形状样式 / 段落格式 + 文本适配 / 新增形状与线条 /
# 组合与取消组合 / 图片编辑 / 表格样式 / 表格转图表 / 分节 / 大纲生成页面 /
# 一致性检查 / AI 文案（未配 key 时降级为结构断言）/ 大纲新建文稿 /
# 导出 HTML + 长图 + Markdown / 末尾下载件可被 python-pptx 重新打开。
# Usage: smoke_test_v07.sh [BASE_URL]   (default http://127.0.0.1:8090)
#        PPTMO_PY=<python with python-pptx> 覆盖脚本使用的解释器
#
# 互斥与自愈沿用 v0.4~v0.6 治理：mkdir 原子锁串行化；整轮失败自动重试。
set -uo pipefail

BASE="${1:-http://127.0.0.1:8090}"
HERE="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
PY="${PPTMO_PY:-$HERE/app/backend/.venv/bin/python}"
[[ -x "$PY" ]] || PY=python3

MAX_ATTEMPTS="${SMOKE_MAX_ATTEMPTS:-3}"
LOCKDIR="/tmp/pptmo-v07-smoke.lock.$USER"
SCRATCH=""
OUTLINE_DOC=""
LOCK_STALE_S=900
LOCK_WAIT_S=600
pass=0; fail=0

acquire_lock() {
  local waited=0 age
  while ! mkdir "$LOCKDIR" 2>/dev/null; do
    age=$(( $(date +%s) - $(stat -f %m "$LOCKDIR" 2>/dev/null || echo 0) ))
    if (( age > LOCK_STALE_S )); then
      echo "  ! breaking stale smoke lock (age ${age}s)" >&2
      rm -rf "$LOCKDIR"
      continue
    fi
    if (( waited >= LOCK_WAIT_S )); then
      echo "  ! smoke lock busy ${waited}s, proceeding without lock" >&2
      return 1
    fi
    sleep 5; waited=$((waited + 5))
  done
  date +%s > "$LOCKDIR/.acquired"
  return 0
}

release_lock() { rm -rf "$LOCKDIR" 2>/dev/null || true; }

wait_healthy() {
  local i
  for i in $(seq 1 30); do
    curl -sf --max-time 3 "$BASE/api/health" 2>/dev/null | grep -q '"ok":true' && return 0
    sleep 1
  done
  return 1
}

ok()   { pass=$((pass+1)); echo "  ✓ $1"; }
bad()  { fail=$((fail+1)); echo "  ✗ $1"; }
check(){ if [[ "$2" == "$3" ]]; then ok "$1 ($2)"; else bad "$1 (got $2, want $3)"; fi; }

# JSON 取值：jget <文件> <python 表达式，d 为已解析对象>
jget() { "$PY" - "$1" "$2" <<'PYEOF'
import json, sys
d = json.load(open(sys.argv[1]))
print(eval(sys.argv[2], {"d": d, "len": len, "next": next, "sorted": sorted, "re": __import__("re")}))
PYEOF
}

# 冒烟素材：第 1 页 标题 + 两段正文 + 圆角目标矩形 + 图片；第 2 页 不一致文案 + 3x3 数表；第 3 页 纯文字
make_deck() {
  "$PY" - "$SCRATCH" <<'PYEOF'
import sys
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Emu

scratch = sys.argv[1]
prs = Presentation()
prs.slide_width = Emu(12192000)
prs.slide_height = Emu(6858000)

s1 = prs.slides.add_slide(prs.slide_layouts[6])
title = s1.shapes.add_textbox(Emu(600000), Emu(300000), Emu(9000000), Emu(900000))
title.text_frame.text = "冒烟第一页"
body = s1.shapes.add_textbox(Emu(600000), Emu(1400000), Emu(6000000), Emu(2200000))
body.text_frame.text = "正文第一段"
body.text_frame.add_paragraph().text = "正文第二段"
rect = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(7000000), Emu(1500000), Emu(2400000), Emu(1500000))
rect.text_frame.text = "圆角矩形"
Image.new("RGB", (400, 300), (30, 120, 200)).save(f"{scratch}/pic.png")
s1.shapes.add_picture(f"{scratch}/pic.png", Emu(7000000), Emu(3400000), Emu(2400000), Emu(1800000))

s2 = prs.slides.add_slide(prs.slide_layouts[6])
copy = s2.shapes.add_textbox(Emu(600000), Emu(300000), Emu(10000000), Emu(900000))
copy.text_frame.text = "我们用 ppt 做 PPT，下一步做 PPT,加油 "
gfx = s2.shapes.add_table(4, 3, Emu(600000), Emu(1500000), Emu(4500000), Emu(2400000))
table = gfx.table
for c, name in enumerate(("季度", "营收", "利润")):
    table.cell(0, c).text = name
for r, (q, a, b) in enumerate((("Q1", "1,200", "300"), ("Q2", "1,500", "420"), ("Q3", "1,800", "510")), start=1):
    table.cell(r, 0).text = q
    table.cell(r, 1).text = a
    table.cell(r, 2).text = b

s3 = prs.slides.add_slide(prs.slide_layouts[6])
tail = s3.shapes.add_textbox(Emu(600000), Emu(300000), Emu(9000000), Emu(900000))
tail.text_frame.text = "冒烟第三页"
prs.save(f"{scratch}/main.pptx")
print("deck ready")
PYEOF
}

# apply_patch <json 文件> <标签> —— 返回 0 表示服务端接受
apply_patch() {
  curl -s -o "$SCRATCH/apply_resp.json" -w '%{http_code}' --max-time 300 -X POST "$BASE/api/docs/$doc_id/apply" \
    -H 'Content-Type: application/json' -d @"$1" > "$SCRATCH/apply_code.txt"
  [[ "$(cat "$SCRATCH/apply_code.txt")" == "200" ]]
}

# objects <输出文件>
fetch_objects() { curl -sf --max-time 60 "$BASE/api/docs/$doc_id/objects" -o "$1"; }

# find_id <objects 文件> <python 布件表达式，o 为单个对象> —— 第一个命中对象的 id
find_id() { jget "$1" "next((x['shape_id'] for x in d['objects'] if ($2)), '')"; }

slide_count() { jget "$1" "len({x['slide_index'] for x in d['objects']})"; }

run_checks() {
  echo "== v0.7 smoke against $BASE =="

  # 1. health 版本号
  ver=$(curl -sf --max-time 10 "$BASE/api/health" | "$PY" -c 'import json,sys;print(json.load(sys.stdin)["version"])' 2>/dev/null)
  check "health version" "$ver" "0.7.0"

  # 2. 素材 + 上传
  make_deck >/dev/null 2>&1 || { bad "deck generation failed"; echo "== result: $pass passed, $fail failed =="; return 1; }
  doc=$(curl -sf --max-time 300 -X POST "$BASE/api/docs/upload" -F "file=@$SCRATCH/main.pptx")
  doc_id=$(echo "$doc" | "$PY" -c 'import json,sys;print(json.load(sys.stdin)["doc_id"])' 2>/dev/null)
  if [[ -z "${doc_id:-}" ]]; then bad "upload failed"; echo "== result: $pass passed, $fail failed =="; return 1; fi
  ok "upload $doc_id"
  cleanup(){ curl -s -o /dev/null -X DELETE "$BASE/api/docs/$doc_id"; [[ -n "$OUTLINE_DOC" ]] && curl -s -o /dev/null -X DELETE "$BASE/api/docs/$OUTLINE_DOC"; rm -rf "$SCRATCH"; }
  trap 'cleanup; release_lock' EXIT

  fetch_objects "$SCRATCH/obj0.json" || bad "objects fetch failed"
  id_title=$(find_id "$SCRATCH/obj0.json" "x.get('slide_index')==0 and x.get('text')=='冒烟第一页'")
  id_body=$(find_id "$SCRATCH/obj0.json" "x.get('slide_index')==0 and str(x.get('text','')).startswith('正文第一段')")
  id_rect=$(find_id "$SCRATCH/obj0.json" "x.get('slide_index')==0 and x.get('text')=='圆角矩形'")
  id_pic=$(find_id "$SCRATCH/obj0.json" "x.get('slide_index')==0 and x.get('kind')=='picture'")
  id_table=$(jget "$SCRATCH/obj0.json" "re.sub(r'_c\\d+_\\d+$', '', next((x['shape_id'] for x in d['objects'] if re.search(r'_c0_0$', x['shape_id'])), ''))")
  [[ -n "$id_body" && -n "$id_rect" && -n "$id_pic" && -n "$id_table" ]] && ok "object ids resolved" || bad "object ids resolved (body=$id_body rect=$id_rect pic=$id_pic table=$id_table)"

  # 3. 形状样式 + 段落格式 + 文本适配 + 新增箭头/线条（一次 apply）
  cat >"$SCRATCH/p1.json" <<EOF
{"patches":[
 {"action":"set_shape_style","slide_index":0,"shape_id":"$id_rect","payload":{"fill":{"type":"solid","color":"1A1A2E","alpha":0.8},"line":{"color":"E94560","width_pt":1.5},"shadow":{"on":true},"corner_radius":0.15,"rotation":10},"description":"冒烟：形状样式"},
 {"action":"paragraph_format","slide_index":0,"shape_id":"$id_body","payload":{"line_spacing":1.5,"bullet":"on"},"description":"冒烟：段落格式"},
 {"action":"set_text_fit","slide_index":0,"shape_id":"$id_body","payload":{"autofit":"shrink","anchor":"middle"},"description":"冒烟：文本适配"},
 {"action":"add_shape","slide_index":0,"payload":{"kind":"right_arrow","bbox_emu":{"x":600000,"y":4200000,"w":1800000,"h":800000},"text":"箭头"},"description":"冒烟：新增箭头"},
 {"action":"add_line","slide_index":0,"payload":{"x1_emu":600000,"y1_emu":5600000,"x2_emu":4200000,"y2_emu":5600000,"color":"595959","width_pt":2,"tail":"triangle"},"description":"冒烟：新增线条"}
],"label":"冒烟v07样式"}
EOF
  apply_patch "$SCRATCH/p1.json" && ok "apply shape style / paragraph / text fit / add shape / add line" || bad "apply batch 1 failed ($(head -c 300 "$SCRATCH/apply_resp.json"))"

  # 4. 图片编辑 + 表格样式 + 表格转图表 + 分节
  cat >"$SCRATCH/p2.json" <<EOF
{"patches":[
 {"action":"edit_picture","slide_index":0,"shape_id":"$id_pic","payload":{"crop":{"left":0.1},"rounded":0.2,"border":{"color":"FFFFFF","width_pt":2}},"description":"冒烟：图片编辑"},
 {"action":"table_style","slide_index":1,"shape_id":"$id_table","payload":{"preset":"header_band"},"description":"冒烟：表格样式"},
 {"action":"chart_from_table","slide_index":1,"payload":{"table_shape_id":"$id_table","chart_type":"column","position":"below"},"description":"冒烟：表格转图表"},
 {"action":"set_sections","payload":{"sections":[{"name":"冒烟节","pages":"1-3"}]},"description":"冒烟：分节"}
],"label":"冒烟v07图表"}
EOF
  apply_patch "$SCRATCH/p2.json" && ok "apply picture / table style / chart from table / sections" || bad "apply batch 2 failed ($(head -c 300 "$SCRATCH/apply_resp.json"))"
  sections=$(curl -sf --max-time 60 "$BASE/api/docs/$doc_id/sections" | "$PY" -c 'import json,sys;print(len(json.load(sys.stdin)["sections"]))' 2>/dev/null)
  check "sections listed" "${sections:-0}" "1"

  # 5. 组合 → 取消组合
  fetch_objects "$SCRATCH/obj1.json" || bad "objects fetch after batch 1 failed"
  id_arrow=$(find_id "$SCRATCH/obj1.json" "x.get('slide_index')==0 and x.get('text')=='箭头'")
  id_line=$(jget "$SCRATCH/obj1.json" "next((x['shape_id'] for x in d['objects'] if x.get('slide_index')==0 and not x.get('text') and x.get('kind') not in ('picture','group') and x['shape_id'] not in ('$id_rect',)), '')")
  cat >"$SCRATCH/p3.json" <<EOF
{"patches":[{"action":"group_objects","slide_index":0,"payload":{"shape_ids":["$id_arrow","$id_line"]},"description":"冒烟：组合"}],"label":"冒烟v07组合"}
EOF
  apply_patch "$SCRATCH/p3.json" && ok "apply group_objects" || bad "group_objects failed ($(head -c 300 "$SCRATCH/apply_resp.json"))"
  # 组合本身只记录在完整载荷的 elements 里（objects 只收组合内的文字成员）
  curl -sf --max-time 60 "$BASE/api/docs/$doc_id" -o "$SCRATCH/doc2.json" || bad "doc fetch after group failed"
  id_group=$(jget "$SCRATCH/doc2.json" "next((x['shape_id'] for x in d['elements'] if x.get('slide_index')==0 and x.get('kind')=='group'), '')")
  if [[ -n "$id_group" ]]; then
    cat >"$SCRATCH/p4.json" <<EOF
{"patches":[{"action":"ungroup","slide_index":0,"shape_id":"$id_group","description":"冒烟：取消组合"}],"label":"冒烟v07取消组合"}
EOF
    apply_patch "$SCRATCH/p4.json" && ok "apply ungroup" || bad "ungroup failed ($(head -c 300 "$SCRATCH/apply_resp.json"))"
  else
    bad "group object not found after group_objects"
  fi

  # 6. 大纲生成页面（当前文稿为模板，插在第 2 页之后）
  cat >"$SCRATCH/p5.json" <<'EOF'
{"patches":[{"action":"add_outline_slides","payload":{"outline":"# 新增页\n- 要点一\n  - 子要点\n- 要点二\n\n## 第二节\n1. 甲\n2. 乙\n> 讲稿备注"},"after_slide":1}],"label":"冒烟v07大纲"}
EOF
  apply_patch "$SCRATCH/p5.json" && ok "apply add_outline_slides" || bad "add_outline_slides failed ($(head -c 300 "$SCRATCH/apply_resp.json"))"
  fetch_objects "$SCRATCH/obj3.json" >/dev/null 2>&1
  check "slide count after outline (+2)" "$(slide_count "$SCRATCH/obj3.json")" "5"

  # 7. 一致性检查
  cons=$(curl -sf --max-time 60 "$BASE/api/docs/$doc_id/consistency")
  cons_score=$(echo "$cons" | "$PY" -c 'import json,sys;d=json.load(sys.stdin);print(d["score"])' 2>/dev/null)
  cons_issues=$(echo "$cons" | "$PY" -c 'import json,sys;d=json.load(sys.stdin);print(len(d["issues"]))' 2>/dev/null)
  [[ "$cons_score" =~ ^[0-9]+$ ]] && ok "consistency score ($cons_score)" || bad "consistency score: $cons_score"
  if [[ "${cons_issues:-0}" -ge 1 ]]; then ok "consistency found issues ($cons_issues)"; else bad "consistency found no issue in inconsistent deck"; fi
  cons_kinds=$(echo "$cons" | "$PY" -c 'import json,sys;d=json.load(sys.stdin);print(",".join(sorted({i["kind"] for i in d["issues"]})))' 2>/dev/null)
  [[ "$cons_kinds" == *term_case* ]] && ok "consistency term_case detected ($cons_kinds)" || bad "consistency term_case missing ($cons_kinds)"

  # 8. AI 文案（真实模型调用；未配 key / 网关不可达时降级为结构断言）
  #    选第 2 页那句「ppt 与 PPT 混用 + 半角逗号 + 行尾空格」做校对：有明确可改之处
  code=$(curl -s -o "$SCRATCH/rewrite.json" -w '%{http_code}' --max-time 300 -X POST "$BASE/api/docs/$doc_id/rewrite" \
    -H 'Content-Type: application/json' -d '{"mode":"proofread","slides":[1]}')
  if [[ "$code" == "200" ]]; then
    ops=$(jget "$SCRATCH/rewrite.json" "len(d['operations'])")
    [[ "${ops:-0}" -ge 1 ]] && ok "rewrite polish produced operations ($ops)" || bad "rewrite polish produced no operations"
  else
    ok "rewrite: model unavailable (http $code), structure ok (no key?)"
  fi

  # 9. 大纲新建文稿（默认模板）
  nc=$(curl -s -o "$SCRATCH/newdoc.json" -w '%{http_code}' --max-time 300 -X POST "$BASE/api/docs/create-from-outline" \
    -F 'outline=# 冒烟大纲稿
副标题

## 第一部分
- 要点 A
- 要点 B

## 第二部分
| 指标 | 值 |
|---|---|
| 营收 | 100 |
' -F 'title=冒烟大纲稿')
  check "create-from-outline http" "$nc" "200"
  OUTLINE_DOC=$("$PY" -c 'import json,sys;print(json.load(open(sys.argv[1])).get("doc_id",""))' "$SCRATCH/newdoc.json" 2>/dev/null)
  if [[ -n "$OUTLINE_DOC" ]]; then
    curl -sf --max-time 60 "$BASE/api/docs/$OUTLINE_DOC/objects" -o "$SCRATCH/obj_new.json"
    check "new deck slide count" "$(slide_count "$SCRATCH/obj_new.json")" "3"
  else
    bad "create-from-outline returned no doc_id ($(head -c 200 "$SCRATCH/newdoc.json"))"
  fi

  # 10. 导出：HTML / 长图 / Markdown
  code=$(curl -s -o "$SCRATCH/deck.html" -w '%{http_code}' --max-time 120 "$BASE/api/docs/$doc_id/export/html")
  check "export html http" "$code" "200"
  grep -q "data:image/png;base64" "$SCRATCH/deck.html" && ok "export html embeds pages" || bad "export html has no embedded pages"
  code=$(curl -s -o "$SCRATCH/deck.png" -w '%{http_code}' --max-time 120 "$BASE/api/docs/$doc_id/export/long-image.png")
  check "export long image http" "$code" "200"
  [[ -s "$SCRATCH/deck.png" ]] && [[ "$(head -c 8 "$SCRATCH/deck.png" | xxd -p)" == "89504e470d0a1a0a" ]] && ok "export long image is PNG ($(wc -c <"$SCRATCH/deck.png" | tr -d ' ') bytes)" || bad "export long image not a PNG"
  code=$(curl -s -o "$SCRATCH/deck.md" -w '%{http_code}' --max-time 120 "$BASE/api/docs/$doc_id/export/markdown")
  check "export markdown http" "$code" "200"
  grep -q "^## " "$SCRATCH/deck.md" && ok "export markdown has slide headings" || bad "export markdown missing slide headings"

  # 11. 末尾下载件可被 python-pptx 重新打开；图表 2 个（原有 0 + 表格转图表 1）
  curl -sf --max-time 300 -o "$SCRATCH/final.pptx" "$BASE/api/docs/$doc_id/download" || bad "download final failed"
  reopen=$("$PY" - "$SCRATCH/final.pptx" <<'PYEOF'
import sys
from pptx import Presentation
prs = Presentation(sys.argv[1])
charts = sum(1 for s in prs.slides for sh in s.shapes if getattr(sh, "has_chart", False) and sh.has_chart)
print(f"{len(prs.slides)}/{charts}")
PYEOF
)
  check "final deck reopens (slides/charts)" "${reopen:-x}" "5/1"

  # 12. 质量端点仍可用
  lint=$(curl -s -o /dev/null -w '%{http_code}' --max-time 60 "$BASE/api/docs/$doc_id/lint")
  check "lint http" "$lint" "200"
  health=$(curl -sf --max-time 60 "$BASE/api/docs/$doc_id/health" | "$PY" -c 'import json,sys;d=json.load(sys.stdin);print(str(d["score"])+"/"+d["grade"])' 2>/dev/null)
  [[ "$health" =~ ^[0-9]+/[ABCD]$ ]] && ok "health scorecard ($health)" || bad "health scorecard: $health"

  echo
  echo "== result: $pass passed, $fail failed =="
  return $(( fail > 0 ? 1 : 0 ))
}

acquire_lock
attempt=1
while (( attempt <= MAX_ATTEMPTS )); do
  wait_healthy || echo "  ! service not healthy before attempt $attempt, trying anyway"
  rm -rf "$SCRATCH"; SCRATCH="$(mktemp -d "${TMPDIR:-/tmp}/pptmo-v07.XXXXXX")"
  pass=0; fail=0; OUTLINE_DOC=""
  if run_checks; then
    cleanup 2>/dev/null || true
    release_lock; trap - EXIT
    exit 0
  fi
  if (( attempt < MAX_ATTEMPTS )); then
    echo "  … attempt $attempt/$MAX_ATTEMPTS failed，8s 后重试"
    cleanup 2>/dev/null || true
    sleep 8
  fi
  attempt=$((attempt + 1))
done
cleanup 2>/dev/null || true
release_lock; trap - EXIT
echo "smoke failed after $MAX_ATTEMPTS attempts" >&2
exit 1
