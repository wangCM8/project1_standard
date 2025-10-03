using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace TelerikWinFormsApp5.MyControls
{
    internal class MyTreeNode : TreeNode
    {
        public string IP { get; private set; }
        public MyTreeNode(string ip)
        {
            IP = ip;
        }
        public MyTreeNode(string ip, string text)
        {
            IP = ip;
            Text = text;
        }
        public MyTreeNode(MyTreeNode node)
        {
            IP = node.IP;
        }        
        public MyTreeNode(MyTreeNode node, string text)
        {
            IP = node.IP;
            Text = text;
        }
    }
}
