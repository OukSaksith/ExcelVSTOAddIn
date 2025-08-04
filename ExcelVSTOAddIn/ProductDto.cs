using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace ExcelVSTOAddIn
{

        public class ProductDto
        {
            [JsonProperty("proId")]
            public string ProId { get; set; }

            [JsonProperty("proName")]
            public string ProName { get; set; }

            [JsonProperty("price")]
            public decimal Price { get; set; }
       
    }
}
