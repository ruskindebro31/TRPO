using MvcLab1.Models;

namespace MvcLab1.Data;

public static class SeedData
{
    public static async Task InitializeAsync(AppDbContext context)
    {
        if (context.WorkTasks.Any())
            return;

        var tasks = new[]
        {
            new WorkTask
            {
                Title = "Настроить CI",
                Description = "Настроить pipeline сборки и деплоя",
                Priority = "Высокий",
                DueDate = DateTime.Today.AddDays(3),
                Assignee = "Иванов И.И.",
                Status = "В работе",
                IsCompleted = false
            },
            new WorkTask
            {
                Title = "Подготовить отчёт ЛР2",
                Description = "Модели, репозиторий, CRUD, ответы на вопросы",
                Priority = "Критичный",
                DueDate = DateTime.Today,
                Assignee = "Петров П.П.",
                Status = "К выполнению",
                IsCompleted = false
            },
            new WorkTask
            {
                Title = "Исправить баги в модуле задач",
                Description = "Просроченная задача для демонстрации IsOverdue",
                Priority = "Средний",
                DueDate = DateTime.Today.AddDays(-2),
                Assignee = "Сидоров С.С.",
                Status = "К выполнению",
                IsCompleted = false
            },
            new WorkTask
            {
                Title = "Code review",
                Description = "Проверка pull request по лабораторной",
                Priority = "Низкий",
                DueDate = DateTime.Today.AddDays(-5),
                Assignee = "Козлова А.А.",
                Status = "Выполнено",
                IsCompleted = true
            }
        };

        await context.WorkTasks.AddRangeAsync(tasks);
        await context.SaveChangesAsync();
    }
}
