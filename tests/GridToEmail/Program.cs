using System;

namespace AxialSqlTools
{
    internal static class Program
    {
        private static void Main()
        {
            ExportPlanTests.Run();
            RecipientTests.Run();
            AttachmentTests.Run();
            BodyTests.Run();
            TransportTests.Run();
            DeliveryTests.Run();
            Console.WriteLine("Grid to Email tests passed.");
        }
    }
}
