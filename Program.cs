// Install-Package Microsoft.AspNetCore.Components.Forms -Version 8.0.8
// Install-Package Microsoft.EntityFrameworkCore.InMemory
// Install-Package EPPlus

// For testing use file: "___TestTable.xlsx"

using Microsoft.EntityFrameworkCore;
using ExcelToDB.Data;
using ExcelToDB.Models;

var builder = WebApplication.CreateBuilder(args);

// ƒобавл€ем контекст базы данных в пам€ти
builder.Services.AddDbContext<AppDbContext>(options =>
    options.UseInMemoryDatabase("ItemsDb"));

// Add services to the container.
builder.Services.AddRazorPages();

var app = builder.Build();

// Configure the HTTP request pipeline.
if (!app.Environment.IsDevelopment())
{
    app.UseExceptionHandler("/Error");
    // The default HSTS value is 30 days. You may want to change this for production scenarios, see https://aka.ms/aspnetcore-hsts.
    app.UseHsts();
}

app.UseHttpsRedirection();
app.UseStaticFiles();
app.UseRouting();
app.UseAuthorization();
app.MapRazorPages();

app.Run();
