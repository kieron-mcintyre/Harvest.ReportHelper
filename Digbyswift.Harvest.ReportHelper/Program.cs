using System;
using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using OfficeOpenXml;

namespace Harvest.ReportHelper
{
    public sealed class Program
    {
        public static async Task Main(string[] args)
        {
            try
            {
                var runner = new Runner();
                
                await Console.Out.WriteLineAsync("Using downloads folder: %USERPROFILE%\\Downloads");

                do
                {
                    var option = await Runner.GetOptionAsync();
                    if (option > 0)
                    {
                        if (!await runner.TryGetFileNameAsync())
                            continue;
                    
                        switch (option)
                        {
                            // Check for issues
                            case 1:
                                await runner.RunCheckAsync();
                                break;

                            // Clean
                            case 2:
                                await runner.RunCleanAsync();
                                break;
                        
                            // Clean & Split
                            case 3:
                                await runner.RunCleanAsync(deleteClientColumn: false, allowPrefix: false);
                                
                                var clientNames = await runner.FindClientNamesAsync();
                                foreach (var clientName in clientNames)
                                {
                                    await runner.SplitForClientAsync(clientName);
                                }

                                break;
                        }
                    }

                    await Console.Out.WriteAsync("Continue? [Y/n]: ");
                    
                } while ((Console.ReadLine()?.ToUpper() ?? "Y") != "N");

            }
            catch (Exception ex)
            {
                await Console.Error.WriteLineAsync((ex.InnerException ?? ex).Message);
            }
        }
    }
}
