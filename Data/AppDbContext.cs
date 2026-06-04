using Microsoft.EntityFrameworkCore;
using MvcLab1.Models;

namespace MvcLab1.Data;

public class AppDbContext : DbContext
{
    public AppDbContext(DbContextOptions<AppDbContext> options)
        : base(options)
    {
    }

    public DbSet<WorkTask> WorkTasks { get; set; }

    protected override void OnModelCreating(ModelBuilder modelBuilder)
    {
        base.OnModelCreating(modelBuilder);

        modelBuilder.Entity<WorkTask>(entity =>
        {
            entity.HasKey(t => t.Id);

            entity.Property(t => t.Title)
                .IsRequired()
                .HasMaxLength(100);

            entity.Property(t => t.Description)
                .HasMaxLength(500);

            entity.Property(t => t.Priority)
                .IsRequired()
                .HasMaxLength(20);

            entity.Property(t => t.Status)
                .IsRequired()
                .HasMaxLength(30);

            entity.Property(t => t.Assignee)
                .HasMaxLength(100);

            entity.Property(t => t.DueDate)
                .HasColumnType("date");

            entity.HasIndex(t => t.Priority)
                .HasDatabaseName("IX_WorkTasks_Priority");

            entity.HasIndex(t => t.DueDate)
                .HasDatabaseName("IX_WorkTasks_DueDate");
        });
    }
}
