import { useState, useEffect, useMemo } from "react";
import { Card, CardContent } from "@/components/ui/card";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { motion } from "framer-motion";
import { BarChart, Bar, XAxis, YAxis, Tooltip, PieChart, Pie, Cell, ResponsiveContainer } from "recharts";
import jsPDF from "jspdf";
import "jspdf-autotable";
import * as XLSX from "xlsx";

// Single-file React component that includes:
// - adicionar/despachar tarefas
// - responsável, prioridade, categoria, prazo
// - filtros, busca
// - export CSV / Excel / PDF
// - envio por WhatsApp
// - login simples (nome apenas, sem senhas)
// - dashboard com gráficos (recharts)
// - salvamento em localStorage

export default function TaskAgendaFull() {
  // Auth (simple): user just enters a name to identify themselves
  const [currentUser, setCurrentUser] = useState(null);
  const [loginName, setLoginName] = useState("");

  // Task fields
  const [tasks, setTasks] = useState([]);
  const [newTask, setNewTask] = useState("");
  const [responsible, setResponsible] = useState("");
  const [priority, setPriority] = useState("Média");
  const [category, setCategory] = useState("");
  const [deadline, setDeadline] = useState("");

  // UI state
  const [query, setQuery] = useState("");
  const [filterResponsible, setFilterResponsible] = useState("");
  const [filterPriority, setFilterPriority] = useState("");
  const [filterStatus, setFilterStatus] = useState(""); // "", "done", "pending"
  const [filterCategory, setFilterCategory] = useState("");
  const [showDashboard, setShowDashboard] = useState(false);

  useEffect(() => {
    const saved = localStorage.getItem("tasks-agenda-full");
    const savedUser = localStorage.getItem("tasks-agenda-user");
    if (saved) setTasks(JSON.parse(saved));
    if (savedUser) setCurrentUser(JSON.parse(savedUser));
  }, []);

  useEffect(() => {
    localStorage.setItem("tasks-agenda-full", JSON.stringify(tasks));
  }, [tasks]);

  useEffect(() => {
    localStorage.setItem("tasks-agenda-user", JSON.stringify(currentUser));
  }, [currentUser]);

  const login = () => {
    if (!loginName.trim()) return;
    setCurrentUser({ name: loginName.trim() });
    setLoginName("");
  };

  const logout = () => setCurrentUser(null);

  const addTask = () => {
    if (!newTask.trim() || !responsible.trim()) return;
    setTasks([
      ...tasks,
      {
        id: Date.now(),
        text: newTask,
        responsible,
        priority,
        category,
        deadline,
        done: false,
        createdBy: currentUser ? currentUser.name : "Gestor",
      },
    ]);
    setNewTask("");
    setResponsible("");
    setPriority("Média");
    setCategory("");
    setDeadline("");
  };

  const toggleTask = (id) => {
    setTasks(tasks.map((t) => (t.id === id ? { ...t, done: !t.done } : t)));
  };

  const deleteTask = (id) => {
    if (!confirm("Excluir esta tarefa?")) return;
    setTasks(tasks.filter((t) => t.id !== id));
  };

  const filtered = useMemo(() => {
    return tasks
      .filter((t) => (query ? t.text.toLowerCase().includes(query.toLowerCase()) : true))
      .filter((t) => (filterResponsible ? t.responsible === filterResponsible : true))
      .filter((t) => (filterPriority ? t.priority === filterPriority : true))
      .filter((t) => (filterCategory ? t.category === filterCategory : true))
      .filter((t) => (filterStatus === "done" ? t.done : filterStatus === "pending" ? !t.done : true));
  }, [tasks, query, filterResponsible, filterPriority, filterCategory, filterStatus]);

  // Export helpers
  const exportCSV = () => {
    const rows = [
      ["ID", "Tarefa", "Responsável", "Prioridade", "Categoria", "Prazo", "Concluída", "Criado por"],
      ...tasks.map((t) => [t.id, t.text, t.responsible, t.priority, t.category || "", t.deadline || "", t.done ? "Sim" : "Não", t.createdBy || ""]),
    ];
    const csv = rows.map((r) => r.map((c) => `"${String(c).replace(/"/g, '""')}"`).join(",")).join("
");
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `tarefas_${new Date().toISOString()}.csv`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const exportExcel = () => {
    const ws = XLSX.utils.json_to_sheet(
      tasks.map((t) => ({
        ID: t.id,
        Tarefa: t.text,
        Responsavel: t.responsible,
        Prioridade: t.priority,
        Categoria: t.category || "",
        Prazo: t.deadline || "",
        Concluida: t.done ? "Sim" : "Não",
        CriadoPor: t.createdBy || "",
      }))
    );
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Tarefas");
    XLSX.writeFile(wb, `tarefas_${new Date().toISOString()}.xlsx`);
  };

  const exportPDF = () => {
    const doc = new jsPDF();
    doc.setFontSize(14);
    doc.text("Exportação de Tarefas", 14, 16);
    const rows = tasks.map((t) => [t.id, t.text, t.responsible, t.priority, t.category || "", t.deadline || "", t.done ? "Sim" : "Não"]);
    // @ts-ignore
    doc.autoTable({ head: [["ID", "Tarefa", "Responsável", "Prioridade", "Categoria", "Prazo", "Concluída"]], body: rows, startY: 22 });
    doc.save(`tarefas_${new Date().toISOString()}.pdf`);
  };

  const sendWhatsApp = (task) => {
    const text = `Tarefa: ${task.text}%0AResponsável: ${task.responsible}%0APrioridade: ${task.priority}%0APrazo: ${task.deadline || 'sem prazo'}%0ADesde: ${task.createdBy || 'Gestor'}`;
    // Opens WhatsApp chat - user must have number; here we open a generic message for the user to choose contact
    window.open(`https://wa.me/?text=${encodeURIComponent(decodeURIComponent(text))}`, "_blank");
  };

  // Dashboard data
  const dashboardData = useMemo(() => {
    const byResponsible = {};
    const priorityCount = { Alta: 0, Média: 0, Baixa: 0 };
    tasks.forEach((t) => {
      byResponsible[t.responsible] = (byResponsible[t.responsible] || 0) + 1;
      priorityCount[t.priority] = (priorityCount[t.priority] || 0) + 1;
    });
    const barData = Object.keys(byResponsible).map((k) => ({ name: k, value: byResponsible[k] }));
    const pieData = Object.keys(priorityCount).map((k) => ({ name: k, value: priorityCount[k] }));
    return { barData, pieData };
  }, [tasks]);

  const uniqueResponsibles = useMemo(() => Array.from(new Set(tasks.map((t) => t.responsible))).sort(), [tasks]);
  const uniqueCategories = useMemo(() => Array.from(new Set(tasks.map((t) => t.category).filter(Boolean))).sort(), [tasks]);

  return (
    <div className="min-h-screen bg-gray-50 p-6 md:p-12">
      <div className="max-w-6xl mx-auto">
        <div className="flex justify-between items-center mb-6">
          <h1 className="text-2xl md:text-3xl font-bold">Agenda de Execução — Sistema Completo</h1>
          <div className="flex items-center gap-3">
            {currentUser ? (
              <>
                <span className="text-sm">Logado como <strong>{currentUser.name}</strong></span>
                <Button onClick={logout}>Sair</Button>
              </>
            ) : (
              <div className="flex gap-2 items-center">
                <Input placeholder="Seu nome" value={loginName} onChange={(e) => setLoginName(e.target.value)} />
                <Button onClick={login}>Entrar</Button>
              </div>
            )}
          </div>
        </div>

        <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
          <Card className="lg:col-span-1">
            <CardContent>
              <h2 className="font-semibold mb-3">Nova tarefa</h2>
              <div className="flex flex-col gap-2">
                <Input placeholder="Descrição da tarefa" value={newTask} onChange={(e) => setNewTask(e.target.value)} />
                <Input placeholder="Responsável" value={responsible} onChange={(e) => setResponsible(e.target.value)} />
                <select value={priority} onChange={(e) => setPriority(e.target.value)} className="rounded p-2 border">
                  <option>Alta</option>
                  <option>Média</option>
                  <option>Baixa</option>
                </select>
                <Input placeholder="Categoria" value={category} onChange={(e) => setCategory(e.target.value)} />
                <Input type="date" value={deadline} onChange={(e) => setDeadline(e.target.value)} />
                <Button onClick={addTask} className="w-full">Despachar</Button>
              </div>

              <div className="mt-4 border-t pt-3">
                <h3 className="font-medium">Exportar / Ações</h3>
                <div className="flex gap-2 mt-2">
                  <Button onClick={exportCSV}>Exportar CSV</Button>
                  <Button onClick={exportExcel}>Exportar Excel</Button>
                  <Button onClick={exportPDF}>Exportar PDF</Button>
                </div>
                <div className="mt-2">
                  <Button onClick={() => { navigator.clipboard.writeText(JSON.stringify(tasks)); alert('JSON copiado para a área de transferência'); }}>Copiar JSON</Button>
                </div>
              </div>
            </CardContent>
          </Card>

          <Card className="lg:col-span-2">
            <CardContent>
              <div className="flex flex-col md:flex-row md:items-center md:justify-between gap-4 mb-4">
                <div className="flex gap-2 items-center flex-1">
                  <Input placeholder="Buscar tarefa" value={query} onChange={(e) => setQuery(e.target.value)} />
                </div>

                <div className="flex gap-2 items-center">
                  <select value={filterResponsible} onChange={(e) => setFilterResponsible(e.target.value)} className="rounded p-2 border">
                    <option value="">Todos os responsáveis</option>
                    {uniqueResponsibles.map((r) => (
                      <option key={r} value={r}>{r}</option>
                    ))}
                  </select>

                  <select value={filterPriority} onChange={(e) => setFilterPriority(e.target.value)} className="rounded p-2 border">
                    <option value="">Todas prioridades</option>
                    <option>Alta</option>
                    <option>Média</option>
                    <option>Baixa</option>
                  </select>

                  <select value={filterCategory} onChange={(e) => setFilterCategory(e.target.value)} className="rounded p-2 border">
                    <option value="">Todas categorias</option>
                    {uniqueCategories.map((c) => (
                      <option key={c} value={c}>{c}</option>
                    ))}
                  </select>

                  <select value={filterStatus} onChange={(e) => setFilterStatus(e.target.value)} className="rounded p-2 border">
                    <option value="">Todas</option>
                    <option value="pending">Pendentes</option>
                    <option value="done">Concluídas</option>
                  </select>

                  <Button onClick={() => { setFilterPriority(""); setFilterCategory(""); setFilterResponsible(""); setFilterStatus(""); setQuery(""); }}>Limpar</Button>
                </div>
              </div>

              <div className="space-y-3 max-h-[60vh] overflow-auto">
                {filtered.length === 0 && <div className="text-center text-sm text-gray-500">Nenhuma tarefa encontrada</div>}
                {filtered.map((task) => (
                  <motion.div key={task.id} initial={{ opacity: 0, y: 8 }} animate={{ opacity: 1, y: 0 }}>
                    <div className={`p-4 rounded-xl shadow border ${task.done ? "bg-green-50" : "bg-white"}`}>
                      <div className="flex justify-between items-start gap-4">
                        <div className="flex-1">
                          <div className="flex items-center gap-3">
                            <span className={`text-lg font-semibold ${task.done ? 'line-through text-gray-500' : ''}`}>{task.text}</span>
                            <span className="text-xs px-2 py-1 rounded-full border text-gray-600">{task.priority}</span>
                          </div>

                          <div className="mt-1 text-sm text-gray-700">
                            <div>Responsável: <strong>{task.responsible}</strong></div>
                            {task.category && <div>Categoria: {task.category}</div>}
                            {task.deadline && <div>Prazo: {task.deadline}</div>}
                            <div>Criado por: {task.createdBy}</div>
                          </div>
                        </div>

                        <div className="flex flex-col gap-2 items-end">
                          <div className="flex gap-2">
                            <Button onClick={() => toggleTask(task.id)}>{task.done ? 'Reabrir' : 'Concluir'}</Button>
                            <Button onClick={() => sendWhatsApp(task)}>WhatsApp</Button>
                          </div>
                          <div className="flex gap-2 mt-2">
                            <Button onClick={() => { const note = prompt('Editar descrição', task.text); if (note !== null) setTasks(tasks.map(t => t.id === task.id ? { ...t, text: note } : t)); }}>Editar</Button>
                            <Button onClick={() => deleteTask(task.id)}>Excluir</Button>
                          </div>
                        </div>
                      </div>
                    </div>
                  </motion.div>
                ))}
              </div>

              <div className="mt-6">
                <div className="flex justify-between items-center">
                  <div>
                    <h3 className="font-semibold">Visão geral</h3>
                    <div className="text-sm text-gray-600">Total: {tasks.length} • Filtradas: {filtered.length}</div>
                  </div>
                  <div className="flex gap-2">
                    <Button onClick={() => setShowDashboard(!showDashboard)}>{showDashboard ? 'Ocultar painel' : 'Mostrar painel'}</Button>
                    <Button onClick={() => { navigator.clipboard.writeText(JSON.stringify(filtered)); alert('Tarefas filtradas copiadas (JSON)'); }}>Copiar filtradas</Button>
                  </div>
                </div>

                {showDashboard && (
                  <div className="grid grid-cols-1 md:grid-cols-2 gap-4 mt-4 h-80">
                    <Card>
                      <CardContent>
                        <h4 className="font-medium mb-2">Tarefas por responsável</h4>
                        <ResponsiveContainer width="100%" height={200}>
                          <BarChart data={dashboardData.barData} margin={{ top: 10, right: 20, left: 0, bottom: 0 }}>
                            <XAxis dataKey="name" />
                            <YAxis allowDecimals={false} />
                            <Tooltip />
                            <Bar dataKey="value" />
                          </BarChart>
                        </ResponsiveContainer>
                      </CardContent>
                    </Card>

                    <Card>
                      <CardContent>
                        <h4 className="font-medium mb-2">Tarefas por prioridade</h4>
                        <ResponsiveContainer width="100%" height={200}>
                          <PieChart>
                            <Pie data={dashboardData.pieData} dataKey="value" nameKey="name" outerRadius={70} fill="#8884d8" label>
                              {dashboardData.pieData.map((entry, index) => (
                                <Cell key={`cell-${index}`} fill={["#f43f5e", "#f59e0b", "#10b981"][index % 3]} />
                              ))}
                            </Pie>
                            <Tooltip />
                          </PieChart>
                        </ResponsiveContainer>
                      </CardContent>
                    </Card>
                  </div>
                )}
              </div>
            </CardContent>
          </Card>
        </div>

      </div>
    </div>
  );
}
