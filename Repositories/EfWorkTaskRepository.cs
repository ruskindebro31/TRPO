using Microsoft.EntityFrameworkCore;
using MvcLab1.Data;
using MvcLab1.Models;

namespace MvcLab1.Repositories;

/// <summary>
/// Репозиторий задач на Entity Framework Core (вариант 8, лабораторная №3).
/// </summary>
public class EfWorkTaskRepository : IWorkTaskRepository
{
    private readonly AppDbContext _context;

    public EfWorkTaskRepository(AppDbContext context)
    {
        _context = context;
    }

    public IEnumerable<WorkTask> GetAll() =>
        _context.WorkTasks.AsNoTracking().ToList();

    public WorkTask? GetById(int id) =>
        _context.WorkTasks.Find(id);

    public void Add(WorkTask task)
    {
        _context.WorkTasks.Add(task);
        _context.SaveChanges();
    }

    public void Update(WorkTask task)
    {
        _context.WorkTasks.Update(task);
        _context.SaveChanges();
    }

    public void Delete(int id)
    {
        var task = GetById(id);
        if (task != null)
        {
            _context.WorkTasks.Remove(task);
            _context.SaveChanges();
        }
    }

    public IEnumerable<WorkTask> GetByPriority(string priority) =>
        _context.WorkTasks
            .AsNoTracking()
            .Where(t => t.Priority == priority)
            .ToList();

    public IEnumerable<WorkTask> GetOverdue() =>
        _context.WorkTasks
            .AsNoTracking()
            .AsEnumerable()
            .Where(t => t.IsOverdue());
}
