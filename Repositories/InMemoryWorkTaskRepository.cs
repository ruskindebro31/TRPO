using MvcLab1.Models;

namespace MvcLab1.Repositories;

public class InMemoryWorkTaskRepository : IWorkTaskRepository
{
    private readonly List<WorkTask> _tasks;
    private int _nextId = 1;

    public InMemoryWorkTaskRepository()
    {
        _tasks = new List<WorkTask>();
        SeedData();
    }

    private void SeedData()
    {
        Add(new WorkTask
        {
            Title = "Настроить CI",
            Description = "Настроить pipeline сборки и деплоя",
            Priority = "Высокий",
            DueDate = DateTime.Today.AddDays(3),
            Assignee = "Иванов И.И.",
            Status = "В работе",
            IsCompleted = false
        });

        Add(new WorkTask
        {
            Title = "Подготовить отчёт ЛР2",
            Description = "Модели, репозиторий, CRUD, ответы на вопросы",
            Priority = "Критичный",
            DueDate = DateTime.Today,
            Assignee = "Петров П.П.",
            Status = "К выполнению",
            IsCompleted = false
        });

        Add(new WorkTask
        {
            Title = "Исправить баги в модуле задач",
            Description = "Просроченная задача для демонстрации IsOverdue",
            Priority = "Средний",
            DueDate = DateTime.Today.AddDays(-2),
            Assignee = "Сидоров С.С.",
            Status = "К выполнению",
            IsCompleted = false
        });

        Add(new WorkTask
        {
            Title = "Code review",
            Description = "Проверка pull request по лабораторной",
            Priority = "Низкий",
            DueDate = DateTime.Today.AddDays(-5),
            Assignee = "Козлова А.А.",
            Status = "Выполнено",
            IsCompleted = true
        });
    }

    public IEnumerable<WorkTask> GetAll() => _tasks;

    public WorkTask? GetById(int id) =>
        _tasks.FirstOrDefault(t => t.Id == id);

    public void Add(WorkTask task)
    {
        task.Id = _nextId++;
        _tasks.Add(task);
    }

    public void Update(WorkTask task)
    {
        var existing = GetById(task.Id);
        if (existing != null)
        {
            existing.Title = task.Title;
            existing.Description = task.Description;
            existing.Priority = task.Priority;
            existing.DueDate = task.DueDate;
            existing.Assignee = task.Assignee;
            existing.Status = task.Status;
            existing.IsCompleted = task.IsCompleted;
        }
    }

    public void Delete(int id)
    {
        var task = GetById(id);
        if (task != null)
            _tasks.Remove(task);
    }

    public IEnumerable<WorkTask> GetByPriority(string priority) =>
        _tasks.Where(t => t.Priority.Equals(priority, StringComparison.OrdinalIgnoreCase));

    public IEnumerable<WorkTask> GetOverdue() =>
        _tasks.Where(t => t.IsOverdue());
}
