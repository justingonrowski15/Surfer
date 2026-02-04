
using System;
using System.Xml;

namespace Surfer.Core.LegacyLogic
{
    public static class modComParseXML
    {
        // Return a string giving the element names and attributes
        // for this node's subtree separated by | characters.
        public static string GetAttributesAndNames(XmlElement xml_node)
        {
            try
            {
                string result = "";
                int i;
                XmlNode child;

                // Get this element's attributes.
                result = "";
                for (i = 0; i < xml_node.Attributes.Count; i++)
                {
                    result = result + "|" +
                        xml_node.Name + " " +
                        xml_node.Attributes[i].Name;
                }

                // If the element has a single text child,
                // add the element's name.
                if ((xml_node.ChildNodes.Count == 1) &&
                   (xml_node.FirstChild.NodeType == XmlNodeType.Text))
                {
                    // It's a text node. Use its name.
                    result = result + "|" + xml_node.Name;
                }
                else
                {
                    // Get the sub-tree's names and attributes.
                    foreach (XmlNode childNode in xml_node.ChildNodes)
                    {
                        child = childNode;
                        if (child is XmlElement)
                        {
                            result = result + "|" + GetAttributesAndNames((XmlElement)child);
                        }
                    }
                }

                if (result.Length > 0)
                {
                    result = result.Substring(1);
                }

                return result;
            }
            catch
            {
                return "";
            }
        }

        // Return a string giving the values of element names and attributes
        // for this node's subtree separated by | characters.
        public static string GetAttributeAndNameValues(XmlElement xml_node)
        {
            try
            {
                string result = "";
                int i;
                XmlNode child;

                // Get this element's attribute values.
                result = "";
                for (i = 0; i < xml_node.Attributes.Count; i++)
                {
                    result = result + "|" +
                        xml_node.Attributes[i].Value;
                }

                // If the element has a single text child,
                // add the text.
                if ((xml_node.ChildNodes.Count == 1) &&
                   (xml_node.FirstChild.NodeType == XmlNodeType.Text))
                {
                    // It's a text node. Use its name.
                    result = result + "|" + xml_node.FirstChild.Value;
                }
                else
                {
                    // Get the sub-tree's name and attribute values.
                    foreach (XmlNode childNode in xml_node.ChildNodes)
                    {
                        child = childNode;
                        if (child is XmlElement)
                        {
                            result = result + "|" + GetAttributeAndNameValues((XmlElement)child);
                        }
                    }
                }

                if (result.Length > 0)
                {
                    result = result.Substring(1);
                }

                return result;
            }
            catch
            {
                return "";
            }
        }
    }
}

