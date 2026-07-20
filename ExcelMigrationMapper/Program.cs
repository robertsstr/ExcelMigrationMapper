using ExcelMigrationMapper;

class Program
{
    static void Main()
    {
        var mapper = new ExcelMapper();

        try
        {
            var logs = mapper.MapSheets(
                @"C:\Users\strauro\Documents\VPL_NAV_2.0\ItemUoM.xlsx",
                @"C:\Users\strauro\Documents\VPL_BC_2.0\ItemUoM_BC.xlsx"
            );

            foreach (var log in logs)
                Console.WriteLine(log);
        }
        catch (Exception ex)
        {
            Console.WriteLine(ex.ToString());
        }

        Console.WriteLine("done");
        Console.ReadKey();
    }
}
