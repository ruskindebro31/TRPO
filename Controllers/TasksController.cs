using Microsoft.AspNetCore.Mvc;
using MvcLab1.Models;
using MvcLab1.Repositories;

namespace MvcLab1.Controllers;

public class TasksController : Controller
{
    private readonly IWorkTaskRepository _repository;

    public TasksController(IWorkTaskRepository repository)
    {
        _repository = repository;
    }

    private static void NormalizeTask(WorkTask task)
    {
        if (task.Status == "Выполнено")
            task.IsCompleted = true;
    }

    public IActionResult Index()
    {
        var tasks = _repository.GetAll();
        return View(tasks);
    }

    public IActionResult Details(int id)
    {
        var task = _repository.GetById(id);
        if (task == null)
            return NotFound();
        return View(task);
    }

    public IActionResult Create()
    {
        return View(new WorkTask { DueDate = DateTime.Today });
    }

    [HttpPost]
    [ValidateAntiForgeryToken]
    public IActionResult Create(WorkTask task)
    {
        if (ModelState.IsValid)
        {
            NormalizeTask(task);
            _repository.Add(task);
            TempData["SuccessMessage"] = "Задача успешно добавлена!";
            return RedirectToAction(nameof(Index));
        }
        return View(task);
    }

    public IActionResult Edit(int id)
    {
        var task = _repository.GetById(id);
        if (task == null)
            return NotFound();
        return View(task);
    }

    [HttpPost]
    [ValidateAntiForgeryToken]
    public IActionResult Edit(int id, WorkTask task)
    {
        if (id != task.Id)
            return BadRequest();

        if (ModelState.IsValid)
        {
            NormalizeTask(task);
            _repository.Update(task);
            TempData["SuccessMessage"] = "Задача успешно обновлена!";
            return RedirectToAction(nameof(Index));
        }
        return View(task);
    }

    public IActionResult Delete(int id)
    {
        var task = _repository.GetById(id);
        if (task == null)
            return NotFound();
        return View(task);
    }

    [HttpPost, ActionName("Delete")]
    [ValidateAntiForgeryToken]
    public IActionResult DeleteConfirmed(int id)
    {
        _repository.Delete(id);
        TempData["SuccessMessage"] = "Задача удалена!";
        return RedirectToAction(nameof(Index));
    }

    public IActionResult Priority(string priority)
    {
        var tasks = _repository.GetByPriority(priority);
        ViewBag.Priority = priority;
        return View("Index", tasks);
    }

    public IActionResult Overdue()
    {
        var tasks = _repository.GetOverdue();
        ViewBag.FilterTitle = "Просроченные задачи";
        return View("Index", tasks);
    }
}
