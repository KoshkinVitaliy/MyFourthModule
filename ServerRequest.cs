using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Http;
using System.Text;
using System.Threading.Tasks;

namespace MyFourthModule
{
    public class ServerRequest
    {
        public async Task<string> GetRequestAsync(string url)
        {
            using (HttpClient client = new HttpClient())
            {
                HttpResponseMessage responce = await client.GetAsync(url);
                if (responce.IsSuccessStatusCode)
                {
                    return await responce.Content.ReadAsStringAsync();
                }
                else
                {
                    return $"Ошибка: {responce.StatusCode}";
                }
            }
        }
    }
}
