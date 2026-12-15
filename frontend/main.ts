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
      checked = ref<number[]>([]),
      table = ref(),
      busy = ref(false);
    const ids = ref<number[]>([]),
      file = ref<File>(),
      report = ref<any>(),
      auth = ref<any>({}),
      input = ref(),
      loading = ref(false);
    // Keep the legacy Excel/API index for 领域 without exposing it in the form.
    const formIndices = computed(() =>
      m.headers.slice(1).map((_: string, i: number) => i).filter((i: number) => i !== 4),
    );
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
        for (const row of list.value) {
          const text = index ? row.fields[index - 1] : row.sub;
          const value = index === 2 && !text ? "查看 / 编辑" : text;
          const length = ctx.measureText(value.slice(0, 128).replace(/\s+/g, " ")).width;
          width = Math.max(width, Math.ceil(length) + (index === 7 ? 52 : 32));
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
        const a = await api("rows?" + new URLSearchParams(f as any));
        if (n !== seq) return;
        if (f.page > 1 && !a.rows.length) {
          f.page = 1;
          return load();
        }
        list.value = a.rows;
        total.value = a.total;
        pis.value = a.pis;
      } finally {
        if (n === seq) loading.value = false;
      }
    }
    function reset() {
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
      if (k === "edit") {
        if (!subs.value.length)
          return ElMessage.warning("请先由管理员为项目关联子系统");
        edit.value = row
          ? JSON.parse(JSON.stringify(row))
          : { p: f.p, d: f.d, s: f.s || undefined, fields: Array(13).fill("") };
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
        if (k === "edit") {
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
        if (k === "edit" || k === "delete") {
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
          ? "需求导入模板.xlsx"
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
      total,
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
      widths, manual, resize, formIndices,
    };
  },
});
function show(e) {
  ElMessage.error(typeof e.message === "string" ? e.message : "操作失败");
}
app.config.errorHandler = show;
app.use(ElementPlus, { locale: zhCn }).mount("#app");
