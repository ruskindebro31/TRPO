using System.ComponentModel.DataAnnotations;

namespace MvcLab1.Models;

/// <summary>
/// Модель «Задача» (вариант 8). Имя WorkTask — из-за конфликта с System.Threading.Tasks.Task.
/// </summary>
public class WorkTask : IValidatableObject
{
    public static readonly string[] AllowedPriorities =
        ["Низкий", "Средний", "Высокий", "Критичный"];

    public static readonly string[] AllowedStatuses =
        ["К выполнению", "В работе", "Выполнено"];

    public WorkTask()
    {
        Title = string.Empty;
        Description = string.Empty;
        Priority = "Средний";
        Assignee = string.Empty;
        Status = "К выполнению";
    }

    public int Id { get; set; }

    [Required(ErrorMessage = "Название задачи обязательно")]
    [StringLength(100, MinimumLength = 3,
        ErrorMessage = "Название должно быть от 3 до 100 символов")]
    [Display(Name = "Название")]
    public string Title { get; set; }

    [StringLength(500, ErrorMessage = "Описание не более 500 символов")]
    [Display(Name = "Описание")]
    public string Description { get; set; }

    [Required(ErrorMessage = "Приоритет обязателен")]
    [Display(Name = "Приоритет")]
    public string Priority { get; set; }

    [Required(ErrorMessage = "Срок выполнения обязателен")]
    [DataType(DataType.Date)]
    [Display(Name = "Срок выполнения")]
    public DateTime DueDate { get; set; }

    [StringLength(100)]
    [Display(Name = "Исполнитель")]
    public string Assignee { get; set; }

    [Required(ErrorMessage = "Статус обязателен")]
    [Display(Name = "Статус")]
    public string Status { get; set; }

    [Display(Name = "Выполнена")]
    public bool IsCompleted { get; set; }

    public bool IsOverdue() =>
        !IsCompleted && DueDate.Date < DateTime.Today;

    public IEnumerable<ValidationResult> Validate(ValidationContext validationContext)
    {
        if (!AllowedPriorities.Contains(Priority))
        {
            yield return new ValidationResult(
                "Приоритет: Низкий, Средний, Высокий или Критичный",
                [nameof(Priority)]);
        }

        if (!AllowedStatuses.Contains(Status))
        {
            yield return new ValidationResult(
                "Статус: К выполнению, В работе или Выполнено",
                [nameof(Status)]);
        }

        if (!IsCompleted && DueDate.Date < DateTime.Today)
        {
            yield return new ValidationResult(
                "Срок не может быть раньше сегодня (для невыполненных задач)",
                [nameof(DueDate)]);
        }
    }
}
