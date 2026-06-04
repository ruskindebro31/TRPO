using MvcLab1.Models;

namespace MvcLab1.Repositories;

public interface IWorkTaskRepository
{
    IEnumerable<WorkTask> GetAll();
    WorkTask? GetById(int id);
    void Add(WorkTask task);
    void Update(WorkTask task);
    void Delete(int id);
    IEnumerable<WorkTask> GetByPriority(string priority);
    IEnumerable<WorkTask> GetOverdue();
}
