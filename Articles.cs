using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace PdfConvert
{
  public class Article
  {
    public string Line { get; set; }
    private string _code;
    public string Code
    {
      get => _code;
      set => _code = value?.Replace(".", "");
    }
    public string EAN { get; set; }
    public string Name { get; set; }
    public string Unit { get; set; }

    private string _quantity;
    public string Quantity
    {
      get => _quantity;
      set => _quantity = value?.Replace(",", ".");
    }

    private string _price;
    public string Price
    {
      get => _price;
      set => _price = value?.Replace(",", ".");
    }

    private string _total;
    public string Total
    {
      get => _total;
      set {
        if (string.IsNullOrEmpty(value))
        {
          _total = value;
          return;
        }

        // Replace commas with dots
        string temp = value.Replace(',', '.');

        // Find the last dot
        int lastDotIndex = temp.LastIndexOf('.');

        if (lastDotIndex == -1)
        {
          // No dots found, just assign
          _total = temp;
        }
        else
        {
          // Remove all other dots
          string beforeLastDot = temp.Substring(0, lastDotIndex).Replace(".", "");
          string afterLastDot = temp.Substring(lastDotIndex);
          _total = beforeLastDot + afterLastDot;
        }
      }
    }
  }
}
