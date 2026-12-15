import {
  createApp,
  ref,
  reactive,
  computed,
  onMounted,
  watch,
} from "vue/dist/vue.esm-bundler.js";
import ElementPlus, { ElMessage, ElMessageBox } from "element-plus";
import zhCn from "element-plus/es/locale/lang/zh-cn";
import "element-plus/dist/index.css";
import "./style.css";
import view from "./view.html?raw";
const app = createApp({
  template: view,
  setup() {
    const m = reactive<any>({
      projects: [],
      subsystems: [],
      links: [],
      domains: [],
      headers: [],
    });
    const f = reactive({
      p: 0,
      d: "",
      s: 0,
      keyword: "",
      pi: "",
      page: 1,
      size: 10,
    });
    const settings = ref(false),
      panel = ref(""),
      edit = ref<any>({ fields: [] }),
      list = ref<any[]>([]),
      pis = ref([]),
      total = ref(0),
      groups = ref(0),
      checked = ref<number[]>([]),
      table = ref(),
      busy = ref(false);
    const ids = ref<number[]>([]),
      file = ref<File>(),
      report = ref<any>(),
      auth = ref<any>({}),
      input = ref(),
      loading = ref(false);
    const formIndices = computed(() => (m.orders?.[f.d]?.slice(1) || []).map((i: number) => i-1));
    const tracing = ref(false), nodes = ref<any[]>([]), rootId = ref<number>();
    // IR is only a grouping level in domain lists. Drop its edges before
    // finding trace roots, but keep incoming AR → SR links and the saved parent.
    const traceNodes = computed(() => nodes.value
      .filter(n => n.kind === "SR" || n.kind === "AR")
      .map(n => n.kind === "SR"
        ? { ...n, parent: undefined, parentCode: "", issues: n.issues.filter((v:string) => !v.startsWith("父需求 IR")) }
        : n));
    const graph = computed(() => new Map(traceNodes.value.map(n => [n.id,n])));
    const roots = computed(() => {
      const linked = new Set(traceNodes.value.flatMap(n => n.children));
      return traceNodes.value.filter(n => !linked.has(n.id));
    });
    const focus = computed(() => rootId.value ? [graph.value.get(rootId.value)].filter(Boolean) : roots.value);
    const destinations = computed(() => m.targets?.[edit.value.d] || []);
    // Keep the stored reference in the same three fields used by Excel.
    const candidates = computed(() => {
      const seen = new Map<string, number>();
      const options = nodes.value.filter(n => n.kind === "SR" && destinations.value.includes(n.d))
        .map(n => {
          const key = JSON.stringify([n.d, n.sub, n.code]);
          seen.set(key, (seen.get(key) || 0) + 1);
          const taken = n.incoming.some((id:number) => graph.value.get(id)?.d !== edit.value.d);
          return { ...n, key, taken, label: [n.code, n.d, n.sub, n.title].join(" · ") + (taken ? "（已有其他领域上游）" : "") };
        });
      return options.map(n => ({...n, ambiguous: seen.get(n.key)! > 1}));
    });
    // Use compound keys so an unresolved reference survives editing the other links.
    const selectedSR = computed(() => {
      const [domain, sub, code] = edit.value.fields.slice(14,17);
      if (!code) return [];
      const subs = sub.split("\n");
      return code.split("\n").map((c:string,i:number) =>
        JSON.stringify([domain, subs.length === 1 ? subs[0] : subs[i], c]));
    });
    function pickSR(keys: string[]) {
      const pairs = keys.map(k => JSON.parse(k));
      const systems = pairs.map(p => p[1]);
      edit.value.fields.splice(14, 3, pairs[0]?.[0] || "不涉及",
        new Set(systems).size === 1 ? systems[0] : systems.join("\n"),
        pairs.map(p => p[2]).join("\n"));
    }
    const sourceDomains = computed(() => edit.value.fields[13] === "SR" ? m.sources?.[edit.value.d] : undefined);
    const selectedAR = computed(() => (edit.value.fields[0] || "").split("\n").filter(Boolean));
    const upstreamOptions = computed(() => {
      const options = new Map();
      for (const n of nodes.value) {
        if (n.kind !== "AR" || !sourceDomains.value?.includes(n.d)) continue;
        const key = [n.d, n.sub, n.code].join("|");
        const other = n.dest && n.dest !== "不涉及" && n.dest !== edit.value.d;
        const disabled = options.has(key) || other;
        const reason = options.has(key) ? "（重号）" : other ? "（已关联" + n.dest + "）" : "";
        options.set(key, {key, d:n.d, disabled, label:[n.code,n.d,n.sub,n.title].join(" · ") + reason});
      }
      for (const key of selectedAR.value) {
        if (!options.has(key)) options.set(key, {key, d:key.includes("|") ? key.split("|")[0] : "", label:key+"（待关联）"});
      }
      const locked = selectedAR.value.map((k:string) => options.get(k)?.d).find(Boolean);
      return [...options.values()].filter(n => !locked || n.d===locked || selectedAR.value.includes(n.key));
    });
    function pickAR(keys:string[]) {
      edit.value.fields[0] = keys.join("\n");
    }
    const parentKind = computed(() => ({SR:"IR", AR:"SR"} as Record<string,string>)[edit.value.fields[13]]);
    const showParent = computed(() => !!parentKind.value && (!tracing.value || parentKind.value === "SR"));
    const parents = computed(() => nodes.value.filter(n => n.kind===parentKind.value && n.d===edit.value.d));
    function changeType(kind:string) {
      const a = edit.value.fields;
      a[14] = kind==="AR" ? "不涉及" : "";
      a[15] = a[16] = "";
      a[17] = "";
    }
    async function refreshGraph() {
      const p = f.p;
      if (!p) return;
      const result = await api("trace?p="+p);
      if (p !== f.p) return;
      nodes.value = result;
      if (!graph.value.has(rootId.value)) rootId.value = undefined;
    }
    async function showGraph() {
      tracing.value = true;
      rootId.value = undefined;
      await refreshGraph();
    }
    async function editNode(id:number) {
      const p = f.p;
      const row = await api("rows/"+id+"?p="+p);
      if (f.p===p) open("edit", row);
    }
    const manual = ref<Record<string, number>>({});
    const widthKey = "axiom:requirement-widths:v1";
    try {
      const saved = JSON.parse(localStorage.getItem(widthKey) || "{}");
      if (saved && typeof saved === "object") manual.value = saved;
    } catch { /* Storage can be disabled. */ }
    function resize(width?: number, _old?: number, column?: { label: string }) {
      if (column && width) manual.value[column.label] = Math.round(width);
      else manual.value = {};
      try { localStorage.setItem(widthKey, JSON.stringify(manual.value)); }
      catch { /* Keep the setting in memory. */ }
    }
    const ctx = document.createElement("canvas").getContext("2d")!;
    const font = getComputedStyle(document.body).fontFamily;
    function flatten(rows: any[]): any[] {
      return rows.flatMap(row => [row, ...flatten(row.children || [])]);
    }
    const pageRows = computed(() => flatten(list.value));
    function expandPage(expand: boolean) {
      for (const row of pageRows.value) {
        if (row.children?.length) table.value?.toggleRowExpansion(row, expand);
      }
    }
    const widths = computed(() => {
      const result: Record<string, number> = {};
      m.headers.forEach((label: string, index: number) => {
        const override = manual.value[label];
        if (Number.isFinite(override) && override > 0) {
          result[label] = override;
          return;
        }
        ctx.font = "600 14px " + font;
        const heading = Math.ceil(ctx.measureText(label).width) + 36;
        ctx.font = "14px " + font;
        const cap = index === 3 ? 400 : 320;
        let width = Math.max(heading, index === 3 ? 170 : 76);
        for (const row of pageRows.value) {
          const text = index ? row.fields[index - 1] : row.sub;
          const value = index === 1 && row.incoming?.length ? row.incoming[0].code : index === 2 && !text ? "查看 / 编辑" : text;
          if (index === 3 && row.fields[16]) {
            width = Math.max(width, Math.ceil(ctx.measureText(row.fields.slice(14,17).join(" · ")).width) + 130);
          }
          const length = ctx.measureText(value.slice(0, 128).replace(/\s+/g, " ")).width;
          width = Math.max(width, Math.ceil(length) + ([106, 85, 100, 118][index] ?? (index === 7 ? 52 : 32)));
          if (width >= cap) break;
        }
        result[label] = Math.max(heading, Math.min(cap, width));
      });
      return result;
    });
    const project = computed(() => m.projects.find((a) => a.id === f.p));
    const subs = computed(() =>
      m.subsystems.filter((a) =>
        m.links.some((b) => b.p === f.p && b.s === a.id),
      ),
    );
    async function api(path: string, data?: any, method?: string) {
      const raw = data instanceof File;
      const r = await fetch("/api/" + path, {
        method: method || (data ? "POST" : "GET"),
        headers: {
          "X-RD": "1",
          "Content-Type": raw ? "application/octet-stream" : "application/json",
        },
        body: raw ? data : JSON.stringify(data),
      });
      if (!r.ok) {
        if (r.status === 403) {
          m.admin = false;
          settings.value = false;
        }
        throw Error((await r.json().catch(() => ({}))).detail || "请求失败");
      }
      return path === "export" ? r.blob() : r.json();
    }
    let seq = 0;
    async function load() {
      const n = ++seq;
      if (!f.p) {
        list.value = [];
        total.value = 0;
        loading.value = false;
        return;
      }
      loading.value = true;
      try {
        const a = await api("rows?tree=true&" + new URLSearchParams(f as any));
        if (n !== seq) return;
        if (f.page > 1 && !a.rows.length) {
          f.page = 1;
          return load();
        }
        list.value = a.rows;
        total.value = a.total;
        groups.value = a.groups;
        pis.value = a.pis;
      } finally {
        if (n === seq) loading.value = false;
      }
    }
    function reset() {
      nodes.value = [];
      rootId.value = undefined;
      if (tracing.value) refreshGraph().catch(show);
      Object.assign(f, { page: 1, s: 0, pi: "", keyword: "" });
      checked.value = [];
      table.value?.clearSelection();
      ids.value = subs.value.map((a) => a.id);
      return load();
    }
    async function meta() {
      const prior = f.p;
      Object.assign(m, await api("meta"));
      if (!m.domains.includes(f.d)) f.d = m.domains[0];
      if (!project.value) f.p = m.projects[0]?.id || 0;
      if (!m.admin) settings.value = false;
      if (prior !== f.p) return reset();
      ids.value = subs.value.map((a) => a.id);
      if (f.s && !ids.value.includes(f.s)) f.s = 0;
      if (tracing.value) await refreshGraph();
      await load();
    }
    onMounted(meta);
    let timer;
    watch(
      () => [f.keyword, f.s, f.pi, f.size],
      () => {
        clearTimeout(timer);
        checked.value = [];
        table.value?.clearSelection();
        f.page = 1;
        timer = setTimeout(() => load().catch(show), 220);
      },
    );
    function open(k: string, row?: any) {
      auth.value = { name: "admin", password: "", old: "" };
      report.value = null;
      file.value = undefined;
      if (k === "edit" || k === "link") {
        if (!subs.value.length)
          return ElMessage.warning("请先由管理员为项目关联子系统");
        edit.value = row
          ? {id: row.id, rev: row.rev, p: row.p, d: row.d, s: row.s, fields: [...row.fields]}
          : { p: f.p, d: f.d, s: f.s || undefined, fields: Array(18).fill("") };
        if (!row) edit.value.fields[13] = "SR";
        else if (sourceDomains.value) edit.value.linkSnapshot = [row.fields[0]];
        else if (row.fields[13] === "AR" && m.targets[row.d])
          edit.value.linkSnapshot = row.fields.slice(14,17);
        if (!tracing.value) refreshGraph().catch(show);
      }
      panel.value = k;
    }
    async function confirm(msg) {
      try {
        await ElMessageBox.confirm(msg, "请确认", {
          type: "warning",
          confirmButtonText: "确定",
          cancelButtonText: "取消",
        });
        return true;
      } catch {
        return false;
      }
    }
    async function submit(k = panel.value) {
      if (busy.value) return;
      busy.value = true;
      try {
        if (k === "edit" || k === "link") {
          if (!edit.value.s) return ElMessage.warning("请选择子系统");
          await api("rows", edit.value);
        } else if (k === "delete") {
          if (
            !(await confirm(
              "删除当前记录「" + edit.value.fields[2] + "」？此操作无法撤销。",
            ))
          )
            return;
          await api(
            "rows/" + edit.value.id + "?rev=" + edit.value.rev,
            undefined,
            "DELETE",
          );
        } else if (k === "import") {
          if (!file.value || report.value) return;
          report.value = await api(
            "import?p=" + f.p + "&d=" + encodeURIComponent(f.d),
            file.value,
          );
          await reset();
          return;
        } else if (k === "links") {
          await api("config", { table: "links", id: f.p, ids: ids.value });
        } else await api(k, auth.value);
        panel.value = "";
        ElMessage.success(
          k === "password" ? "密码已修改，请重新登录" : "操作成功",
        );
        if (k === "edit" || k === "link" || k === "delete") {
          checked.value = [];
          table.value?.clearSelection();
        }
        await meta();
      } finally {
        busy.value = false;
      }
    }
    async function configure(t: string, a?: any, del = false) {
      const label = t === "projects" ? "项目" : "公共子系统";
      let name = "";
      if (del) {
        if (!(await confirm("确认删除" + label + "「" + a.name + "」？")))
          return;
      } else {
        try {
          name = (
            await ElMessageBox.prompt(
              label + "名称",
              (a ? "重命名" : "新建") + label,
              {
                inputValue: a?.name || "",
                inputPattern: /\S/,
                inputErrorMessage: "请输入名称",
              },
            )
          ).value;
        } catch {
          return;
        }
      }
      const draft = ids.value.slice();
      const result = await api("config", {
        table: t,
        id: a?.id,
        name,
        delete: del,
      });
      if (!a && t === "projects") f.p = result;
      await meta();
      await reset();
      if (t === "subsystems")
        ids.value = draft.filter((i) => m.subsystems.some((a) => a.id === i));
      ElMessage.success("已保存");
    }
    async function download(mode) {
      if (mode === "selected" && !checked.value.length)
        return ElMessage.warning("请先勾选需求");
      const a = document.createElement("a");
      a.href = URL.createObjectURL(
        await api("export", { ...f, mode, ids: checked.value }),
      );
      a.download =
        mode === "template"
          ? f.d + "需求导入模板.xlsx"
          : project.value.name + "_" + f.d + "需求.xlsx";
      a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 3000);
    }
    function pick(v) {
      if (!v) return;
      if (!/\.xlsx$/i.test(v.name) || v.size > 10485760)
        return ElMessage.warning("请选择 10 MB 以内的 .xlsx 文件");
      file.value = v;
    }
    return {
      m,
      f,
      settings,
      project,
      subs,
      ids,
      list,
      total, groups, expandPage,
      checked,
      table,
      auth,
      panel,
      edit,
      file,
      report,
      input,
      busy,
      loading,
      pis,
      load,
      meta,
      reset,
      open,
      submit,
      configure,
      download,
      pick,
      widths, manual, resize, formIndices, tracing, traceNodes, graph, focus, rootId,
      sourceDomains, selectedAR, upstreamOptions, pickAR, candidates, selectedSR, pickSR, showGraph, editNode, destinations, changeType, parentKind, showParent, parents,
    };
  },
});
function show(e) {
  ElMessage.error(typeof e.message === "string" ? e.message : "操作失败");
}
app.component("TraceNode", {
  name: "TraceNode",
  props: ["node", "graph", "onEditNode"],
  template: `
    <div class="branch">
      <button class="trace-card" :class="[node.kind,{unresolved:node.issues.length}]" @click="onEditNode(node.id)">
        <small>{{node.d}} · {{node.sub}}</small>
        <strong><b>{{node.kind}}</b>{{node.code}}</strong>
        <span>{{node.title}}</span>
        <small v-if="node.incoming?.length">承接 {{node.incoming.length}} 条上游 AR</small>
        <em v-if="node.issues.length">{{node.issues.join(' · ')}}</em>
        <small v-for="t in node.links.filter(t=>!t.id)" :key="JSON.stringify(t)">{{node.dest}} · {{t.sub}} · {{t.code}}</small>
        <small v-if="node.parentCode && !node.parent">父需求 {{node.parentCode}}</small>
      </button>
      <div v-if="node.children.length" class="branches" :class="{cross:node.kind==='AR'}">
        <trace-node v-for="id in node.children" :key="id" :node="graph.get(id)" :graph="graph" :on-edit-node="onEditNode" />
      </div>
    </div>`
});
app.component("SrPicker", {
  props: ["options", "selected", "domains", "systems"],
  emits: ["pick"],
  setup(props, {emit}) {
    const manual = ref(false), sub = ref(""), code = ref(""), manualDomain = ref("");
    const domain = computed(() => props.selected.length ? JSON.parse(props.selected[0])[0] : "");
    const available = computed(() => {
      const seen = new Map();
      for (const n of props.options) {
        if (!domain.value || n.d === domain.value) seen.set(n.key, n);
      }
      for (const key of props.selected) {
        if (!seen.has(key)) {
          const [d, s, c] = JSON.parse(key);
          seen.set(key, {key, label:[c,d,s,"待关联"].join(" · ")});
        }
      }
      return [...seen.values()];
    });
    function append() {
      const d = domain.value || manualDomain.value;
      if (!d || !sub.value || !code.value.trim()) return ElMessage.warning("请填写完整的协同下游信息");
      const key = JSON.stringify([d,sub.value,code.value.trim()]);
      if (props.selected.includes(key)) return ElMessage.warning("该下游 SR 已选择");
      emit("pick", [...props.selected, key]);
      code.value = "";
    }
    return {domain, available, manual, sub, code, manualDomain, append};
  },
  template: `
    <div class="sr-picker">
      <div class="line">
        <strong>协同下游 · 已选 {{selected.length}} 条 SR</strong>
        <el-button v-if="selected.length" link type="danger" @click="$emit('pick', [])">全部解除</el-button>
        <el-button link type="primary" style="margin-left:auto" @click="manual=!manual">{{manual?'收起手填':'手动添加'}}</el-button>
      </div>
      <el-select :model-value="selected" multiple filterable :reserve-keyword="false" @update:model-value="$emit('pick', $event)"
        placeholder="搜索协同下游SR编号、标题、领域或子系统，可多选"
        no-data-text="暂无可选 SR，可手动添加">
        <el-option v-for="n in available" :key="n.key" :value="n.key" :disabled="(n.ambiguous || n.taken) && !selected.includes(n.key)"
          :label="n.label + (n.ambiguous ? '（重号）' : '')"/>
      </el-select>
      <div class="manual-sr" v-if="manual">
        <el-select v-if="!domain" v-model="manualDomain" placeholder="协同下游领域">
          <el-option v-for="d in domains" :key="d" :value="d"/>
        </el-select>
        <el-select v-model="sub" filterable placeholder="协同下游子系统">
          <el-option v-for="s in systems" :key="s.id" :value="s.name"/>
        </el-select>
        <el-input v-model="code" placeholder="协同下游SR编号" @keyup.enter="append"/>
        <el-button @click="append" type="primary" plain>添加</el-button>
      </div>
      <p>{{domain ? '可继续选择' + domain + '的 SR，切换领域请先全部解除。' : '同一条 AR 的多个下游 SR 需属于同一领域，可跨子系统。'}}</p>
    </div>`
});
app.config.errorHandler = show;
zhCn.el.pagination.pagesize = "组/页";
app.use(ElementPlus, { locale: zhCn }).mount("#app");
