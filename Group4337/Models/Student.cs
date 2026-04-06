using System;
using System.Collections.Generic;

namespace Group4337.Models;

public partial class Student
{
    public int Id { get; set; }

    public string Name { get; set; } = null!;

    public string Type { get; set; } = null!;

    public string? Code { get; set; }

    public decimal Cost { get; set; }
}
