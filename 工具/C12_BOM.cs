using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using SolidWorks.Interop.sldworks;

// Loaded by Windows PowerShell against the locally installed SOLIDWORKS interop.
public sealed class C12Bom
{
    public string AssemblyPath { get; private set; }
    public string Configuration { get; private set; }
    public readonly List<Line> Rows = new List<Line>();

    public sealed class Line
    {
        public string File, Config;
        public int Count;
        public readonly Dictionary<string, string> Fields = new Dictionary<string, string>();
    }

    static readonly string[] Keys = {
        "零件类型", "零件名", "图号", "规格/型号", "品牌", "供应商", "单位", "备注",
        "存货类型", "物料大类", "物料小类", "采购链接", "所属单元", "重量"
    };
    readonly Dictionary<string, Line> index = new Dictionary<string, Line>(StringComparer.OrdinalIgnoreCase);

    public static C12Bom ReadActive()
    {
        var processes = Process.GetProcessesByName("SLDWORKS");
        if (processes.Length != 1)
            throw new InvalidOperationException("请只打开一个 SOLIDWORKS 实例，并激活目标装配体。");
        ISldWorks app;
        try { app = (ISldWorks)Marshal.GetActiveObject("SldWorks.Application"); }
        catch (COMException) {
            app = (ISldWorks)Activator.CreateInstance(Type.GetTypeFromProgID("SldWorks.Application"));
        }
        if (app.GetProcessID() != processes[0].Id)
            throw new InvalidOperationException("未连接到目标 SOLIDWORKS 会话。");
        var model = (IModelDoc2)app.IActiveDoc2;
        if (model == null || model.GetType() != 2 || String.IsNullOrEmpty(model.GetPathName()))
            throw new InvalidOperationException("请在 SOLIDWORKS 中激活已保存的装配体。");
        var cfg = model.ConfigurationManager.ActiveConfiguration;
        var result = new C12Bom { AssemblyPath = model.GetPathName(), Configuration = cfg.Name };
        var root = cfg.GetRootComponent3(true);
        // HasUnloadedComponents also counts deliberately suppressed instances.
        if (root == null || root.GetHiddenUnloadedChildrenCount() > 0)
            throw new InvalidOperationException("存在未加载的组件，请完整打开并解析装配体。");
        result.Visit(root);
        if (result.Rows.Count == 0)
            throw new InvalidOperationException("当前配置没有可导出的零件。");
        return result;
    }

    void Visit(IComponent2 parent)
    {
        var children = (object[])parent.GetChildren();
        if (children == null) throw new InvalidOperationException("无法读取装配体子项，请先完整解析。");
        foreach (IComponent2 c in children)
        {
            if (c.IsSuppressed()) continue;
            var excluded = (Array)c.GetExcludeFromBOM2(1, null); // swThisConfiguration
            if (excluded == null || excluded.Length != 1)
                throw new InvalidOperationException("无法判定 BOM 排除状态：" + c.Name2);
            if (Convert.ToBoolean(excluded.GetValue(0))) continue;
            var doc = (IModelDoc2)c.GetModelDoc2();
            if (doc == null || c.IsSpeedPak || c.GetHiddenUnloadedChildrenCount() > 0)
                throw new InvalidOperationException("请先完整解析组件：" + c.Name2);
            if (doc.GetType() == 2) { Visit(c); continue; }
            var path = c.GetPathName();
            var config = c.ReferencedConfiguration;
            if (doc.GetType() != 1 || String.IsNullOrEmpty(path) || String.IsNullOrEmpty(config))
                throw new InvalidOperationException("无法识别零件文件或配置：" + c.Name2);
            var key = path + "\0" + config;
            Line row;
            if (!index.TryGetValue(key, out row))
            {
                row = new Line { File = path, Config = config };
                var local = doc.Extension.get_CustomPropertyManager(config);
                var global = doc.Extension.get_CustomPropertyManager("");
                foreach (string name in Keys)
                {
                    string value = Read(local, name) ?? Read(global, name);
                    row.Fields[name] = String.IsNullOrEmpty(value) ? null : value;
                }
                index.Add(key, row);
                Rows.Add(row);
            }
            row.Count++;
        }
    }

    static string Read(ICustomPropertyManager manager, string name)
    {
        string raw, resolved;
        bool evaluated, linked;
        int status = manager.Get6(name, false, out raw, out resolved, out evaluated, out linked);
        if (status == 1) return null; // swCustomInfoGetResult_NotPresent
        if (status != 2 || !evaluated)
            throw new InvalidOperationException("无法求值，请重建后重试：" + name);
        return (resolved ?? raw ?? "").Trim();
    }
}
